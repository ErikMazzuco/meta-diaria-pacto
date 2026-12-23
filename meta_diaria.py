"""Meta Diária — envio assistido de mensagens do Pacto pelo WhatsApp Desktop.

Fluxo por aluno (igual ao manual):
  1. seleciona o aluno na lista da meta aberta;
  2. clica em Script, escolhe o script pelos dias do alerta e clica em Usar Script;
  3. troca "Fulano"/"NOME" pelo primeiro nome e "DATADEVENCIMENTO" pela data;
  4. mostra a mensagem numa janelinha e envia sozinho após 3 s
     (Esc pula, Pausar para revisar, digitar no texto pausa);
  5. marca "Usar nono dígito", clica no botão WhatsApp do Pacto, cola a
     mensagem no WhatsApp Desktop, aperta Enter e grava o Simples Registro.

Antes de rodar: abra o Chrome pelo `abrir_chrome.bat`, entre no Pacto e
deixe aberta a Meta diária com a meta desejada selecionada (ex.: Faltosos).
"""

from __future__ import annotations

import os
import random
import re
import subprocess
import time
import tkinter as tk
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import date, datetime
from tkinter import scrolledtext
from urllib.parse import parse_qs, urlparse

import win32clipboard
import win32gui
from playwright.sync_api import Page, TimeoutError as PwTimeout, sync_playwright
from pywinauto import Desktop
from pywinauto.keyboard import send_keys
from pywinauto.uia_defines import IUIA

# ----------------------------------------------------------------- ajustes
PORTA_CHROME = 9222
ESPERA_WHATSAPP_ABRIR = 12.0      # máximo de segundos esperando a conversa certa abrir
CONTAGEM_ENVIO = 3                # segundos para cancelar antes do envio automático
INTERVALO_MINIMO = (0, 0)         # pausa extra mínima entre dois envios (ex.: (5, 10))
SEGUIR_PARA_PROXIMA_META = True   # ao acabar uma meta, abre a próxima com pendências
PAUSAR_AO_TROCAR_META = True      # 1º aluno de cada meta nova espera você conferir
METAS_IGNORADAS: set[str] = set()  # ex.: {"Pós Venda", "Visitantes Antigos"}
METAS_SO_REGISTRO = {"Aluno Wellhub"}  # não envia nada: só grava o Simples Registro
# metas de falta: quem já voltou a treinar também só ganha o Simples Registro
METAS_DE_FALTA = {"Faltosos"}
# metas que nunca enviam sozinhas, ex.: {"Pós Venda"}
METAS_MANUAIS: set[str] = set()
MARCAR_NONO_DIGITO = True
SO_PRIMEIRO_NOME = True

ARQUIVO_LOG = os.path.join(os.path.dirname(os.path.abspath(__file__)), "registro.log")

MARCADORES_NOME = (r"\[Nome do Aluno\]", r"\[Nome\]", r"\bFulano\b", r"\bFULANO\b", r"\bNOME\b")
MARCADOR_DATA = r"(?:\bDATADEVENCIMENTO\b|\bVENCIMENTO\b|\[Data de Vencimento\]|\[Data\]|\bXX/XX/XXXX\b)"
MARCADOR_PLANO = r"\bplano MENSAL\b"  # os scripts do Pós Venda vêm sempre com MENSAL
SCRIPT_CARTAO_RECUSADO = "COBRANÇA NÃO REALIZADA"
PLANOS = {1: "MENSAL", 3: "TRIMESTRAL", 6: "SEMESTRAL", 12: "ANUAL"}


@dataclass
class Aluno:
    matricula: str
    nome: str
    telefone: str
    vencimento: str
    alertas: str
    parcela: str = ""  # código em "Parc 18526", só na meta Parcela Vencida
    plano: str = ""    # MENSAL, TRIMESTRAL… só no Pós Venda
    script: str = ""   # script já decidido, ex.: "RENOVAÇÃO"; vazio = pelos dias
    cartao: str = ""   # 4 últimos dígitos do cartão recusado
    recusa: str = ""   # ex.: "Erro 51: saldo/limite insuficiente"
    aviso: str = ""    # motivo para não enviar sozinho


# ----------------------------------------------------------------- Pacto
class Pacto:
    def __init__(self, page: Page):
        self.page = page

    # --- lista de alunos ---------------------------------------------------
    def matriculas_visiveis(self) -> list[str]:
        # alunos com meta já atendida (Simples Registro feito) ficam de fora
        textos = self.page.locator(".aluno-item:not(.meta-atendida) .aluno-info").all_inner_texts()
        return [m.group(1) for t in textos if (m := re.search(r"Mat:\s*(\d+)", t))]

    # --- metas (coluna da esquerda) -------------------------------------------
    def metas(self) -> list[tuple[str, int, int, bool]]:
        """[(nome, feitos, total, selecionada)] na ordem da tela."""
        itens = self.page.evaluate("""() => [...document.querySelectorAll('.meta-item')].map(e => ({
            nome: (e.querySelector('.meta-descricao')?.innerText || '').split('\\n')[0].trim(),
            texto: e.innerText.replace(/\\s+/g, ' '),
            selecionada: e.classList.contains('selected'),
        }))""")
        resultado = []
        for item in itens:
            conta = re.search(r"(\d+)\s*/\s*(\d+)\s*$", item["texto"].strip())
            if item["nome"] and conta:
                resultado.append((item["nome"], int(conta.group(1)), int(conta.group(2)), item["selecionada"]))
        return resultado

    def meta_atual(self) -> str:
        return next((nome for nome, *_resto, sel in self.metas() if sel), "")

    def abrir_meta(self, nome: str) -> None:
        exato = re.compile(rf"^\s*{re.escape(nome)}(\s|$)")
        self.page.locator(".meta-item").filter(
            has=self.page.locator(".meta-descricao", has_text=exato)).first.click()
        self.page.locator(".meta-item.selected .meta-descricao", has_text=exato).wait_for(timeout=10000)
        self.page.wait_for_timeout(2500)  # a lista de alunos recarrega

    def proxima_pagina(self) -> bool:
        botao = self.page.locator(".pagination button").last
        if botao.count() == 0 or botao.is_disabled():
            return False
        botao.click()
        self.page.wait_for_timeout(2000)
        return True

    def selecionar(self, matricula: str) -> Aluno:
        item = self.page.locator(".aluno-item").filter(has_text=f"Mat: {matricula}").first
        item.click()
        # espera o painel da direita trocar para esse aluno
        self.page.locator(".info-row").filter(has_text=matricula).first.wait_for(timeout=15000)
        self.page.wait_for_timeout(800)

        info = self.page.locator(".info-row").first.inner_text()
        venc = re.search(r"Vencimento:\s*(\d{2}/\d{2}/\d{4})", info)
        alertas = self.page.locator(".alertas-section")
        texto_alertas = alertas.first.inner_text().strip() if alertas.count() else ""
        telefone = self.page.locator(".telefone-numero")
        return Aluno(
            matricula=matricula,
            nome=item.locator(".aluno-nome").inner_text().strip(),
            telefone=telefone.first.inner_text().strip() if telefone.count() else "",
            # em parcela atrasada, o Vencimento do topo é o do plano, não o da parcela
            vencimento=venc.group(1) if venc and not codigo_parcela(texto_alertas) else "",
            alertas=texto_alertas,
            parcela=codigo_parcela(texto_alertas),
        )

    # --- perfil do aluno (só leitura) ----------------------------------------
    @contextmanager
    def perfil(self, aluno: Aluno, aba_perfil: str):
        """Abre o perfil do aluno numa aba à parte e fecha ao terminar."""
        aba = None
        try:
            # só pelo link "Tela cliente" o Pacto leva o login para a aba nova
            with self.page.context.expect_page(timeout=10000) as nova:
                self.page.locator(".aluno-item.selected").get_by_text("Tela cliente").first.click()
            aba = nova.value
            aba.wait_for_url(f"**/perfil-v2/{aluno.matricula}/**", timeout=20000)
            aba.locator(".tabs").get_by_text(aba_perfil, exact=True).first.click(timeout=20000)
            yield aba
        finally:
            if aba:
                aba.close()
            self.page.bring_to_front()

    def buscar_contrato(self, aluno: Aluno) -> None:
        """Pós Venda: decide boas-vindas ou renovação e lê plano e vencimento."""
        aluno.vencimento = ""
        linhas: list[str] = []
        try:
            with self.perfil(aluno, "Contratos") as aba:
                tabela = aba.locator("#pch-table-contrato")
                tabela.locator("td").first.wait_for(timeout=20000)
                aba.wait_for_timeout(500)
                linhas = tabela.locator("tr").filter(has=aba.locator("td")).all_inner_texts()
        except Exception as erro:  # noqa: BLE001 — sem contrato, a pessoa decide
            log(f"não li os contratos: {str(erro)[:150]}")
        aluno.script, aluno.plano, aluno.vencimento, aluno.aviso = analisar_contratos(linhas, date.today())

    # --- parcela e cobrança no cartão (perfil do aluno) -----------------------
    def ler_pactopay(self, aluno: Aluno) -> bool:
        """Vencimento, situação e recusa do cartão pela aba PactoPay.

        Devolve False se a parcela do Motivo não estiver lá.
        """
        celulas = """t => [...t.rows].map(l => [...l.cells].map(c => c.innerText.replace(/\\s+/g, ' ').trim()))"""
        try:
            with self.perfil(aluno, "PactoPay") as aba:
                tabela = aba.locator("#pay-table-parcela-gerada")
                tabela.locator("td").first.wait_for(timeout=12000)
                aba.wait_for_timeout(800)
                parcelas = tabela.evaluate(celulas)
                historico = aba.locator("#pay-tbl-hist-cobranca-cartao-credito")
                tentativas = historico.evaluate(celulas) if historico.count() else []
        except Exception as erro:  # noqa: BLE001 — tenta depois pelo Financeiro
            log(f"não li o PactoPay: {str(erro)[:150]}")
            return False
        parcela = next((p for p in parcelas if len(p) >= 7 and p[0] == aluno.parcela), None)
        if not parcela:
            return False
        # o motivo fica de fora: "cartão cancelado" não é parcela cancelada
        aluno.vencimento, aluno.aviso = escolher_parcela([" ".join(parcela[:6])], aluno.parcela, date.today())
        if "recusad" in parcela[6].lower():
            aluno.script = SCRIPT_CARTAO_RECUSADO
            aluno.recusa, aluno.cartao = analisar_recusa(parcela, tentativas)
            if not aluno.aviso and not (aluno.recusa and aluno.cartao):
                aluno.aviso = "⚠ O cartão foi recusado, mas não li o final do cartão ou o motivo. Confira."
        return True

    def buscar_parcela(self, aluno: Aluno) -> None:
        """Lê a parcela no perfil do aluno: PactoPay e, se não achar, Financeiro."""
        aluno.vencimento = ""  # o do topo é o do plano
        if aluno.parcela and self.ler_pactopay(aluno):
            return
        linhas: list[str] = []
        try:
            with self.perfil(aluno, "Financeiro") as aba:
                tabela = aba.locator("#tbl-prod-cobrados-parcela")
                tabela.locator("td").first.wait_for(timeout=20000)
                for _ in range(10):  # planos longos têm mais de uma página de parcelas
                    pagina = tabela.locator("tr").filter(has=aba.locator("td")).all_inner_texts()
                    if not pagina or pagina[0] in linhas:
                        break
                    linhas += pagina
                    if aluno.parcela and any(x.split()[:1] == [aluno.parcela] for x in pagina):
                        break
                    try:
                        tabela.locator("xpath=following::*[normalize-space(text())='»'][1]").click(timeout=1500)
                    except PwTimeout:
                        break  # não há próxima página
                    aba.wait_for_timeout(1200)
        except Exception as erro:  # noqa: BLE001 — sem a data, usa o código da parcela
            log(f"não li a parcela {aluno.parcela}: {str(erro)[:150]}")
        aluno.vencimento, aluno.aviso = escolher_parcela(linhas, aluno.parcela, date.today())

    # --- script --------------------------------------------------------------
    def aplicar_script(self, aluno: Aluno) -> str:
        self.page.locator(".objetivo-meta-section button", has_text="Script").first.click()
        dialogo = self.page.locator("mat-dialog-container").last
        dialogo.wait_for(timeout=10000)
        self.page.wait_for_timeout(600)

        select = dialogo.locator("select.script-select")
        if select.count():
            opcoes = select.locator("option").all_inner_texts()
            if aluno.script:
                escolhida = next((o for o in opcoes if aluno.script in o.upper()), None)
                if escolhida is None:
                    aluno.aviso = f"⚠ Não achei o script {aluno.script}. Confira."
            else:
                escolhida = escolher_script(opcoes, dias_do_alerta(aluno.alertas))
            if escolhida is not None:
                select.select_option(index=opcoes.index(escolhida))
                self.page.wait_for_timeout(400)
            elif any("VENCID" in o.upper() for o in opcoes):
                aluno.aviso = "⚠ Não achei os dias de atraso para escolher o script. Confira."

        dialogo.get_by_role("button", name="Usar Script").click()
        caixa = self.page.locator("textarea.observacao-textarea")
        caixa.wait_for(timeout=5000)
        self.page.wait_for_function(
            "() => document.querySelector('textarea.observacao-textarea')?.value.trim().length > 0",
            timeout=5000,
        )
        mensagem = preencher(caixa.input_value(), aluno)
        caixa.fill(mensagem)
        return mensagem

    def limpar_mensagem(self) -> None:
        caixa = self.page.locator("textarea.observacao-textarea")
        if caixa.count():
            caixa.fill("")

    # --- WhatsApp ------------------------------------------------------------
    def link_whatsapp(self) -> str:
        """Clica no WhatsApp do Pacto e captura o link que ele abriria.

        O Pacto abre uma janelinha com api.whatsapp.com; em vez disso o link
        é capturado aqui e mandado direto para o WhatsApp Desktop.
        """
        if MARCAR_NONO_DIGITO:
            nono = self.page.locator(".telefone-acoes input[type=checkbox]")
            if nono.count() and not nono.first.is_checked():
                nono.first.check()

        self.page.evaluate("""() => {
            window.__metaLinks = [];
            if (!window.__metaOpenOriginal) {
                window.__metaOpenOriginal = window.open;
                window.open = (url, ...resto) => {
                    if (String(url).includes('whatsapp')) { window.__metaLinks.push(String(url)); return null; }
                    return window.__metaOpenOriginal(url, ...resto);
                };
            }
        }""")
        self.page.locator(".telefone-acoes button.btn-whatsapp").first.click()
        try:
            self.page.wait_for_function("() => window.__metaLinks.length > 0", timeout=10000)
        except PwTimeout:
            raise RuntimeError("O Pacto não gerou o link do WhatsApp (veja se apareceu algum aviso na tela).")
        return self.page.evaluate("window.__metaLinks[0]")

    def simples_registro(self) -> None:
        self.page.locator(".acoes-botoes button", has_text="Simples Registro").first.click()
        try:
            self.page.get_by_text("Simples Registro gravado").first.wait_for(timeout=10000)
        except PwTimeout:
            raise RuntimeError("Mensagem enviada, mas não vi o aviso 'Simples Registro gravado!'. "
                               "Confira no Pacto e registre à mão se precisar.")
        self.page.wait_for_timeout(1500)  # o Pacto recarrega a lista depois de gravar


# ----------------------------------------------------------------- regras
def ja_voltou(alertas: str) -> bool:
    """Aviso do Pacto: 'Aluno já teve acesso após a geração dessa meta'."""
    return bool(re.search(r"já teve acesso", alertas, re.IGNORECASE))


def dias_do_alerta(alertas: str) -> int | None:
    """'8 dias sem acesso' -> 8 ; 'RESGATE | 150 - DIAS' -> 150."""
    m = (re.search(r"(\d+)\s*-?\s*dias?\s+atrasad", alertas, re.IGNORECASE)
         or re.search(r"(\d+)\s*-?\s*dias?\b", alertas, re.IGNORECASE))
    return int(m.group(1)) if m else None


def escolher_parcela(linhas: list[str], codigo: str, hoje: date) -> tuple[str, str]:
    """(vencimento, aviso) da parcela a cobrar; só vale vencimento anterior a hoje.

    1º a parcela do código do Motivo; sem ela, a vencida em aberto mais perto de hoje.
    """
    vencidas = []
    for linha in linhas:
        datas = re.findall(r"\d{2}/\d{2}/\d{4}", linha)
        if not datas:
            continue
        venc = datetime.strptime(datas[0], "%d/%m/%Y").date()
        fechada = re.search(r"\b(pag[oa]|cancelad[oa])\b", linha, re.IGNORECASE)
        if codigo and linha.split()[0] == codigo:
            if venc >= hoje:
                return "", f"⚠ Parcela {codigo} vence em {datas[0]}: ainda não venceu. Confira."
            aviso = f"⚠ Parcela {codigo} já consta como {fechada.group(1).upper()}. Pular?" if fechada else ""
            return datas[0], aviso
        if venc < hoje and not fechada:
            vencidas.append((venc, datas[0]))
    if vencidas:
        return max(vencidas)[1], "⚠ Não achei o código do Motivo; usei a vencida mais recente. Confira."
    if codigo:
        return "", f"⚠ Não achei a data; usei o código da parcela {codigo}. Confira."
    return "", "⚠ Não achei parcela vencida em aberto. Confira."


def analisar_recusa(parcela: list[str], tentativas: list[list[str]]) -> tuple[str, str]:
    """(recusa, final do cartão) da última tentativa recusada da parcela.

    parcela:   [cód, descrição, tentativas, vencimento, valor, status, motivo]
    tentativa: [cód, descrição, titular, cartão, convênio, qtd, data, valor, status]
    """
    m = re.search(r"Recusad\w* em (\d{2}/\d{2}/\d{4}):\s*(.+?)\s*\((\w+)\)", parcela[6], re.IGNORECASE)
    if not m:
        return "", ""
    dia, motivo, codigo = m.groups()
    do_dia = [x for x in tentativas if len(x) >= 9 and x[6].startswith(dia) and x[8] == codigo]
    # a descrição desempata quando há mais de uma cobrança recusada no mesmo dia
    da_parcela = [x for x in do_dia if re.search(rf"{re.escape(parcela[1])}(?!\d)", x[1], re.IGNORECASE)]
    finais = {x[3][-4:] for x in (da_parcela or do_dia) if re.search(r"\d{4}$", x[3])}
    motivo = motivo.rstrip(".")
    return f"Erro {codigo}: {motivo[:1].lower()}{motivo[1:]}", finais.pop() if len(finais) == 1 else ""


def meses_do_contrato(inicio: date, fim: date) -> int:
    """21/12 a 20/01 -> 1; 25/08 a 24/02 -> 6. Devolve 0 se não fechar em meses."""
    dias = (fim - inicio).days + 1
    meses = round(dias / 30.44)
    return meses if meses and abs(dias - meses * 30.44) <= 4 else 0


def analisar_contratos(linhas: list[str], hoje: date) -> tuple[str, str, str, str]:
    """(script, plano, vencimento, aviso) a partir da aba Contratos do perfil.

    Só um contrato na vida = boas-vindas; qualquer contrato anterior = renovação.
    """
    contratos = []
    for linha in linhas:
        datas = re.findall(r"\d{2}/\d{2}/\d{4}", linha)
        if len(datas) >= 2:
            inicio, fim = (datetime.strptime(d, "%d/%m/%Y").date() for d in datas[:2])
            contratos.append((inicio, fim, bool(re.search(r"\bcancelad", linha, re.IGNORECASE))))
    validos = [c for c in contratos if not c[2]]
    if not validos:
        return "", "", "", "⚠ Não consegui ler o contrato. Escolha a mensagem, o plano e a data."
    inicio, fim, _ = max(validos)
    script = "BEM VINDO" if len(contratos) == 1 else "RENOVAÇÃO"
    meses = meses_do_contrato(inicio, fim)
    plano = PLANOS.get(meses, "")
    aviso = ""
    if fim < hoje:
        aviso = "⚠ O contrato mais novo já venceu. Confira."
    elif not plano:
        plano = f"de {meses} MESES" if meses else "[TIPO DO PLANO]"
        aviso = f"⚠ Contrato de {inicio:%d/%m/%Y} a {fim:%d/%m/%Y}: confira o tipo do plano."
    elif len(contratos) > 1 and len(validos) == 1:
        aviso = "⚠ Os contratos anteriores foram cancelados: é boas-vindas ou renovação? Confira."
    return script, plano, f"{fim:%d/%m/%Y}", aviso


def codigo_parcela(alertas: str) -> str:
    """'Motivo 1 DIA ATRASADA - Parc 18526' -> '18526'."""
    m = re.search(r"\bParc\w*\.?\s*:?\s*(\d+)", alertas, re.IGNORECASE)
    return m.group(1) if m else ""


def escolher_script(opcoes: list[str], dias: int | None) -> str | None:
    """Pega o script de maior número de dias que não passe dos dias do aluno."""
    if dias is None or not opcoes:
        return None
    numerados = []
    sem_numero = None
    for texto in opcoes:
        if re.search(r"superior|acima|mais de", texto, re.IGNORECASE):
            continue  # "Atraso superior a 3 dias" não é o script de 3 dias
        m = re.search(r"(\d+)\s*-?\s*DIAS?\b", texto, re.IGNORECASE)
        if m:
            numerados.append((int(m.group(1)), texto))
        elif sem_numero is None:
            sem_numero = texto
    cabem = [n for n in numerados if n[0] <= dias]
    if cabem:
        return max(cabem)[1]
    return sem_numero or (min(numerados)[1] if numerados else None)


def nome_para_mensagem(nome: str) -> str:
    partes = nome.split()
    escolhido = partes[0] if (SO_PRIMEIRO_NOME and partes) else nome
    return " ".join(p.capitalize() if p.lower() not in {"da", "de", "do", "dos", "das"} else p.lower()
                    for p in escolhido.split())


def preencher(texto: str, aluno: Aluno) -> str:
    nome = nome_para_mensagem(aluno.nome)
    for marcador in MARCADORES_NOME:
        texto = re.sub(marcador, lambda _m: nome, texto)
    texto = re.sub(r"\s+!", "!", texto)  # "Fulano !" -> "Ana!"
    if aluno.cartao:
        texto = texto.replace("final 0000", f"final {aluno.cartao}")
    if aluno.recusa:
        texto = re.sub(r"não foi autorizada\.", lambda _m: f"não foi autorizada. {aluno.recusa}.", texto, count=1)
    if aluno.plano:
        texto = re.sub(MARCADOR_PLANO, f"plano {aluno.plano}", texto)
    if aluno.vencimento:
        texto = re.sub(MARCADOR_DATA, aluno.vencimento, texto)
    elif aluno.parcela:
        codigo = f"código {aluno.parcela}"
        texto = re.sub(rf"parcela (?:com vencimento em|de) {MARCADOR_DATA}", f"parcela {codigo}", texto)
        texto = re.sub(rf"vencida em {MARCADOR_DATA}", f"da parcela {codigo}", texto)
    return texto


def pendencias(texto: str) -> list[str]:
    # além dos conhecidos, qualquer [coisa entre colchetes] e "final 0000"
    padrao = "|".join((*MARCADORES_NOME, MARCADOR_DATA, r"\[[^\]\n]+\]", r"final 0000"))
    return list(dict.fromkeys(m.group(0) for m in re.finditer(padrao, texto)))


def ler_link(url: str) -> tuple[str, str]:
    """(telefone, texto) do link api.whatsapp.com que o Pacto montou."""
    q = parse_qs(urlparse(url).query)
    telefone = re.sub(r"\D", "", q.get("phone", [""])[0])
    texto = q.get("text", [""])[0].strip()
    if len(telefone) < 12:  # 55 + DDD + número
        raise ConversaNaoConfirmada("Aluno sem telefone válido no Pacto. Nada foi enviado.")
    if not texto:
        raise RuntimeError("O Pacto gerou o link sem mensagem.")
    return telefone, texto


def copiar(texto: str) -> None:
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardText(texto, win32clipboard.CF_UNICODETEXT)
    finally:
        win32clipboard.CloseClipboard()


def log(texto: str) -> None:
    with open(ARQUIVO_LOG, "a", encoding="utf-8") as f:
        f.write(f"{time.strftime('%d/%m %H:%M:%S')}  {texto}\n")


def pids_whatsapp() -> set[int]:
    saida = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq WhatsApp.Root.exe", "/FO", "CSV", "/NH"],
        capture_output=True, text=True, creationflags=subprocess.CREATE_NO_WINDOW,
    ).stdout
    return {int(linha.split('","')[1]) for linha in saida.splitlines() if linha.startswith('"WhatsApp')}


def janela_whatsapp():
    """A janela do WhatsApp Desktop, achada pelo processo (o título não é confiável)."""
    pids = pids_whatsapp()
    for janela in Desktop(backend="uia").windows(visible_only=True):
        if janela.process_id() in pids:
            return janela
    return None


class ConversaNaoConfirmada(RuntimeError):
    """A conversa aberta no WhatsApp não é, com certeza, a do aluno."""


CAMPO_MENSAGEM = "Digite uma mensagem"  # nome do campo: "Digite uma mensagem para <contato>"


def trazer_whatsapp():
    """Abre (se preciso) e põe o WhatsApp Desktop na frente."""
    janela = janela_whatsapp()
    if not janela:
        os.startfile("whatsapp://")
        limite = time.time() + 15
        while time.time() < limite and not (janela := janela_whatsapp()):
            time.sleep(0.5)
        if not janela:
            raise RuntimeError("O WhatsApp Desktop não abriu. Nada foi enviado.")
        time.sleep(1.5)
    if janela.is_minimized():
        janela.restore()
    janela.set_focus()
    time.sleep(0.4)
    return janela


def conversa_em_foco(janela) -> str:
    """Contato da conversa em que o cursor está, ou "" se não estiver em nenhuma.

    Com o aviso "O número … não está no WhatsApp" na tela, o cursor sai do campo de
    mensagem, então a conversa anterior, que continua por trás, não conta.
    """
    if win32gui.GetForegroundWindow() != janela.handle:
        return ""
    try:
        ui = IUIA()
        campo = janela.element_info.element.FindFirst(ui.tree_scope["descendants"], ui.iuia.CreateAndCondition(
            ui.iuia.CreatePropertyCondition(ui.UIA_dll.UIA_ControlTypePropertyId, ui.UIA_dll.UIA_EditControlTypeId),
            ui.iuia.CreatePropertyCondition(ui.UIA_dll.UIA_HasKeyboardFocusPropertyId, True)))
        nome = (campo.CurrentName or "") if campo else ""
    except Exception:  # noqa: BLE001 — a tela está trocando; quem chama tenta de novo
        return ""
    return nome.removeprefix(CAMPO_MENSAGEM).strip() if nome.startswith(CAMPO_MENSAGEM) else ""


def conversa_por_tras(janela) -> str:
    """Contato da conversa aberta, mesmo sem o cursor nela (busca lenta, uns 3 s)."""
    ui = IUIA()
    campos = janela.element_info.element.FindAll(
        ui.tree_scope["descendants"],
        ui.iuia.CreatePropertyCondition(ui.UIA_dll.UIA_ControlTypePropertyId, ui.UIA_dll.UIA_EditControlTypeId))
    for i in range(campos.Length):
        nome = campos.GetElement(i).CurrentName or ""
        if nome.startswith(CAMPO_MENSAGEM):
            return nome.removeprefix(CAMPO_MENSAGEM).strip()
    return ""


def eh_a_conversa(contato: str, telefone: str, anterior: str) -> bool:
    """O contato aberto é o do telefone pedido?

    Contato não salvo aparece pelo número: tem que bater. Contato salvo aparece pelo
    nome: só vale se for diferente da conversa que já estava aberta antes.
    """
    if not contato:
        return False
    if re.fullmatch(r"(?:para\s+)?[+\d\s()\-\u2011\u00a0\u202a-\u202e]+", contato):
        return re.sub(r"\D", "", contato)[-8:] == telefone[-8:]
    return contato != anterior


def abrir_conversa(telefone: str):
    """Abre a conversa do telefone e só devolve (janela, contato) se confirmar que é ela."""
    janela = trazer_whatsapp()
    anterior = conversa_em_foco(janela) or conversa_por_tras(janela)
    os.startfile(f"whatsapp://send?phone={telefone}")
    limite = time.time() + ESPERA_WHATSAPP_ABRIR
    contato = ""
    while time.time() < limite:
        time.sleep(0.4)
        contato = conversa_em_foco(janela)
        if eh_a_conversa(contato, telefone, anterior):
            time.sleep(0.8)  # a conversa tem que continuar a mesma depois de carregar
            if conversa_em_foco(janela) == contato:
                return janela, contato
    if contato:
        raise ConversaNaoConfirmada(
            "Não deu para confirmar que a conversa aberta no WhatsApp é a deste aluno "
            "(ela já estava aberta antes). Nada foi enviado. Confira e envie à mão.")
    raise ConversaNaoConfirmada(
        "O WhatsApp não abriu a conversa deste aluno: o número pode não ter WhatsApp ou estar "
        "errado no Pacto. Nada foi enviado.")


def enviar_no_app(telefone: str, texto: str) -> None:
    """Cola e envia a mensagem, só na conversa confirmada como a do telefone."""
    log(f"abrindo chat {telefone[:4]}…{telefone[-4:]} ({len(texto)} caracteres)")
    janela, contato = abrir_conversa(telefone)
    copiar(texto)
    send_keys("^a{BACKSPACE}")  # limpa rascunho que já estivesse no chat
    send_keys("^v")
    time.sleep(1.2)
    if conversa_em_foco(janela) != contato:  # trocou de conversa no meio: não envia
        raise ConversaNaoConfirmada(
            "A conversa mudou antes do envio. Nada foi enviado, mas pode ter ficado um rascunho no WhatsApp.")
    send_keys("{ENTER}")
    time.sleep(1.5)
    log("colado e Enter enviado")


# ----------------------------------------------------------------- janela
class Painel:
    def __init__(self, pacto: Pacto):
        self.pacto = pacto
        self.fila: list[str] = []
        self.vistos: set[str] = set()
        self.atual: Aluno | None = None
        self.enviados = 0
        self.pulados = 0
        self.ultimo_envio = 0.0
        self.pausa_atual = random.uniform(*INTERVALO_MINIMO)
        self.automatico = True
        self.enviando = False
        self._timer: str | None = None
        self.metas_visitadas: list[str] = []
        self.meta_nova = False
        self.pausa_por_meta = False
        self.so_registro = False

        self.root = tk.Tk()
        self.root.title("Meta Diária")
        self.root.attributes("-topmost", True)
        self.root.geometry("460x470+40+120")

        self.titulo = tk.Label(self.root, font=("Segoe UI", 12, "bold"), anchor="w", justify="left")
        self.titulo.pack(fill="x", padx=10, pady=(10, 0))
        self.detalhe = tk.Label(self.root, font=("Segoe UI", 9), anchor="w", justify="left", fg="#555")
        self.detalhe.pack(fill="x", padx=10)
        self.texto = scrolledtext.ScrolledText(self.root, wrap="word", font=("Segoe UI", 10), height=14)
        self.texto.pack(fill="both", expand=True, padx=10, pady=8)

        barra = tk.Frame(self.root)
        barra.pack(fill="x", padx=10, pady=(0, 6))
        self.b_enviar = tk.Button(barra, text="ENVIAR  (Enter)", bg="#25D366", fg="white",
                                  font=("Segoe UI", 10, "bold"), command=self.enviar)
        self.b_enviar.pack(side="left", expand=True, fill="x", padx=(0, 4))
        tk.Button(barra, text="Pular  (Esc)", command=self.pular).pack(side="left", padx=4)
        self.b_pausar = tk.Button(barra, text="Pausar", width=8, command=self.alternar_automatico)
        self.b_pausar.pack(side="left", padx=4)
        tk.Button(barra, text="Parar", command=self.root.destroy).pack(side="left", padx=(4, 0))

        self.status = tk.Label(self.root, font=("Segoe UI", 10, "bold"), anchor="w", fg="#333")
        self.status.pack(fill="x", padx=10, pady=(0, 8))

        # Enter envia; Shift+Enter quebra linha; Esc pula; digitar no texto pausa
        self.texto.bind("<Shift-Return>", lambda _e: None)
        self.texto.bind("<Return>", lambda _e: (self.enviar(), "break")[1])
        self.texto.bind("<Key>", self._editando, add="+")
        self.root.bind("<Return>", lambda _e: self.enviar())
        self.root.bind("<Escape>", lambda _e: self.pular())
        self.root.after(200, self.proximo)

    def mostrar(self, titulo: str, detalhe: str = "", texto: str = "", status: str = "") -> None:
        self.titulo.config(text=titulo)
        self.detalhe.config(text=detalhe)
        self.texto.config(state="normal")
        self.texto.delete("1.0", "end")
        self.texto.insert("1.0", texto)
        self.status.config(text=status or f"Enviados: {self.enviados}   Pulados: {self.pulados}", fg="#333")
        self.root.update_idletasks()

    def proximo(self) -> None:
        self.atual = None
        self.b_enviar.config(state="disabled")
        if not self.fila:
            novos = [m for m in self.pacto.matriculas_visiveis() if m not in self.vistos]
            if not novos and self.pacto.proxima_pagina():
                novos = [m for m in self.pacto.matriculas_visiveis() if m not in self.vistos]
            if not novos:
                try:
                    trocou = SEGUIR_PARA_PROXIMA_META and self.trocar_meta()
                except Exception as erro:  # noqa: BLE001
                    log(f"erro ao trocar de meta: {erro}")
                    self.mostrar("Erro ao abrir a próxima meta", texto=str(erro)[:600],
                                 status="Abra a meta à mão no Pacto e clique em Pular para seguir.")
                    return
                if trocou:
                    self.root.after(100, self.proximo)
                else:
                    self.mostrar("Tudo concluído ✔", texto="Não há mais alunos pendentes nas metas.\n\n"
                                 f"Metas feitas agora: {', '.join(self.metas_visitadas) or '—'}")
                return
            self.fila = novos

        matricula = self.fila.pop(0)
        self.vistos.add(matricula)
        self.mostrar("Carregando…", f"Mat. {matricula}")
        meta = self.pacto.meta_atual()
        self.so_registro = meta in METAS_SO_REGISTRO
        try:
            aluno = self.pacto.selecionar(matricula)
            voltou = meta in METAS_DE_FALTA and ja_voltou(aluno.alertas)
            self.so_registro = self.so_registro or voltou
            if (aluno.parcela or meta == "Parcela Vencida") and not self.so_registro:
                self.pacto.buscar_parcela(aluno)
            elif meta == "Pós Venda" and not self.so_registro:
                self.pacto.buscar_contrato(aluno)
            mensagem = "" if self.so_registro else self.pacto.aplicar_script(aluno)
        except Exception as erro:  # noqa: BLE001 — mostra e deixa a pessoa decidir
            self.mostrar("Erro neste aluno", f"Mat. {matricula}", str(erro)[:600],
                         "Clique em Pular para seguir.")
            return

        self.atual = aluno
        aviso = ""
        if not self.so_registro:
            aviso = aluno.aviso
            if falta := pendencias(mensagem):
                aviso = "⚠ Ainda tem marcador sem trocar: " + ", ".join(falta)
            if not aluno.telefone:
                aviso = "⚠ Aluno sem telefone cadastrado."
        self.mostrar(
            aluno.nome,
            f"[{meta}]  Mat. {aluno.matricula}   Tel. {aluno.telefone or '—'}   Venc. {aluno.vencimento or '—'}\n"
            f"{aluno.alertas.splitlines()[0] if aluno.alertas else ''}",
            "(O aluno já voltou a treinar: nada é enviado pelo WhatsApp, só grava o Simples Registro.)"
            if voltou else
            "(Meta só de registro: nada é enviado pelo WhatsApp, só grava o Simples Registro.)"
            if self.so_registro else mensagem,
            aviso,
        )
        self.texto.config(state="disabled" if self.so_registro else "normal")
        self.b_enviar.config(text="REGISTRAR  (Enter)" if self.so_registro else "ENVIAR  (Enter)",
                             state="normal" if (aluno.telefone or self.so_registro) else "disabled")
        if aviso:
            self.status.config(fg="#b00020")
            return  # o aviso fica na tela e nada sai sem Enter
        if meta in METAS_MANUAIS:
            # aqui é sempre aluno a aluno; não mexe no modo automático das outras metas
            self.meta_nova = False
            self.status.config(text=f"{meta}: confira o tipo de mensagem e o plano, ajuste o texto"
                                    " e aperte Enter.", fg="#0057b8")
            return
        if self.meta_nova and not voltou:  # a pausa fica para a 1ª mensagem de verdade
            self.meta_nova = False
            if PAUSAR_AO_TROCAR_META and self.automatico:
                self.alternar_automatico()
                self.pausa_por_meta = True
                self.status.config(text=f"Nova meta: {meta}. Confira e aperte Enter (ou Retomar);"
                                        " o resto da meta segue sozinho.", fg="#0057b8")
                return
        if self.automatico and not aviso:
            self.contar(CONTAGEM_ENVIO)

    def trocar_meta(self) -> bool:
        """Abre a próxima meta (na ordem da tela) que ainda tem alunos pendentes."""
        atual = self.pacto.meta_atual()
        if atual and atual not in self.metas_visitadas:
            self.metas_visitadas.append(atual)
        for nome, feitos, total, _sel in self.pacto.metas():
            if feitos < total and nome not in self.metas_visitadas and nome not in METAS_IGNORADAS:
                self.mostrar(f"Abrindo meta {nome}…", f"{feitos}/{total} feitos")
                log(f"--- meta {nome} ({feitos}/{total})")
                self.pacto.abrir_meta(nome)
                self.metas_visitadas.append(nome)
                self.vistos.clear()  # o mesmo aluno pode estar em outra meta
                self.meta_nova = True
                return True
        return False

    # --- envio automático com contagem ---------------------------------------
    def contar(self, restante: int) -> None:
        if restante <= 0:
            self._timer = None
            self.enviar()
            return
        self.status.config(text=f"{'Registrando' if self.so_registro else 'Enviando'} em {restante}s…  (Esc pula · Pausar para revisar)", fg="#b35c00")
        self._timer = self.root.after(1000, self.contar, restante - 1)

    def cancelar_contagem(self) -> None:
        if self._timer:
            self.root.after_cancel(self._timer)
            self._timer = None
        self.status.config(fg="#333")

    def alternar_automatico(self) -> None:
        self.automatico = not self.automatico
        self.pausa_por_meta = False
        self.b_pausar.config(text="Pausar" if self.automatico else "Retomar")
        if self.automatico:
            if self.atual and str(self.b_enviar["state"]) == "normal":
                self.contar(CONTAGEM_ENVIO)
        else:
            self.cancelar_contagem()
            self.status.config(text="Pausado: revise e clique em ENVIAR, ou em Retomar.")

    def _editando(self, evento) -> None:
        if self._timer and evento.keysym not in ("Return", "Escape"):
            self.cancelar_contagem()
            self.status.config(text="Editando: clique em ENVIAR (ou Enter) quando terminar.")

    def enviar(self) -> None:
        if self.enviando or not self.atual or str(self.b_enviar["state"]) == "disabled":
            return
        self.cancelar_contagem()
        if self.pausa_por_meta:
            # Enter no 1º aluno da meta nova = conferido: o resto segue no automático
            self.pausa_por_meta = False
            self.alternar_automatico()
            self.cancelar_contagem()
        self.b_enviar.config(state="disabled")
        self.enviando = True
        try:
            if self.so_registro:
                self._so_registrar()
            else:
                self._enviar()
        finally:
            self.enviando = False

    def _so_registrar(self) -> None:
        log(f"REGISTRAR (sem WhatsApp) {self.atual.nome} (Mat. {self.atual.matricula})")
        self.status.config(text="Gravando Simples Registro…")
        self.root.update_idletasks()
        try:
            self.pacto.simples_registro()
            log("Simples Registro gravado")
        except Exception as erro:  # noqa: BLE001
            log(f"erro no Simples Registro: {erro}")
            self.mostrar("Atenção", texto=str(erro)[:600], status="Clique em Pular para seguir.")
            return
        self.enviados += 1
        self.root.after(300, self.proximo)

    def _enviar(self) -> None:
        # o que estiver na caixa da janelinha é o que vai (dá para editar antes)
        editado = self.texto.get("1.0", "end").strip()
        self.pacto.page.locator("textarea.observacao-textarea").fill(editado)

        espera = self.pausa_atual - (time.time() - self.ultimo_envio)
        while espera > 0:
            self.status.config(text=f"Aguardando {espera:.0f}s para não parecer envio em massa…")
            self.root.update_idletasks()
            time.sleep(0.5)
            espera = self.pausa_atual - (time.time() - self.ultimo_envio)

        self.status.config(text="Abrindo WhatsApp… não mexa no mouse/teclado")
        self.root.update_idletasks()
        try:
            log(f"ENVIAR {self.atual.nome} (Mat. {self.atual.matricula})")
            enviar_no_app(*ler_link(self.pacto.link_whatsapp()))
        except Exception as erro:  # noqa: BLE001
            log(f"erro ao enviar: {erro}")
            self.mostrar(f"NÃO enviado: {self.atual.nome}", texto=str(erro)[:600], status="Clique em Pular para seguir.")
            return

        self.enviados += 1
        self.ultimo_envio = time.time()
        self.pausa_atual = random.uniform(*INTERVALO_MINIMO)
        self.pacto.page.bring_to_front()
        self.root.lift()
        self.root.focus_force()
        self.status.config(text="Enviado. Gravando Simples Registro…")
        self.root.update_idletasks()
        try:
            self.pacto.simples_registro()
            log("Simples Registro gravado")
        except Exception as erro:  # noqa: BLE001
            log(f"erro no Simples Registro: {erro}")
            self.mostrar("Atenção", texto=str(erro)[:600], status="Clique em Pular para seguir.")
            return
        self.root.after(300, self.proximo)

    def pular(self) -> None:
        self.cancelar_contagem()
        if self.enviando:
            return  # não pula no meio de um envio
        if self.atual:
            self.pulados += 1
            self.pacto.limpar_mensagem()
        self.root.after(50, self.proximo)


def achar_aba_meta(browser) -> Page:
    for contexto in browser.contexts:
        for page in contexto.pages:
            if "meta-diaria" in page.url:
                return page
    raise SystemExit("Não achei a aba da Meta diária. Abra o Pacto pelo abrir_chrome.bat e entre na Meta diária.")


def main() -> None:
    with sync_playwright() as p:
        try:
            browser = p.chromium.connect_over_cdp(f"http://localhost:{PORTA_CHROME}")
        except Exception:
            raise SystemExit("Não consegui conectar no Chrome. Feche o Chrome e abra pelo abrir_chrome.bat.")
        page = achar_aba_meta(browser)
        page.bring_to_front()
        Painel(Pacto(page)).root.mainloop()


if __name__ == "__main__":
    main()
