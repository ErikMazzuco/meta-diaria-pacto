# Meta Diária — automação do CRM Pacto com WhatsApp

Ferramenta em Python que automatiza a **meta diária de contatos** de uma academia no
CRM [Pacto](https://pactosolucoes.com.br/). Ela faz sozinha o trabalho repetitivo
de cada contato, e uma pessoa acompanha tudo e pode cancelar qualquer envio:

1. percorre as metas do dia (Faltosos, Aniversariantes, Vencidos, Renovação,
   Ex-Alunos, Parcela Vencida…) e os alunos pendentes de cada uma;
2. escolhe o script de mensagem certo, pelos dias do alerta
   (ex.: "8 dias sem acesso" → script de 8 dias);
3. personaliza o texto: primeiro nome, data de vencimento do plano ou da parcela;
4. envia pelo **WhatsApp Desktop**;
5. grava o **Simples Registro** no Pacto, o que conclui a meta do aluno.

Antes de cada envio, uma janela de controle mostra a mensagem por **3 segundos**.
Nesse tempo dá para cancelar (Esc), pausar ou editar o texto.

## Por que

Fazer a meta à mão leva vários cliques por aluno: abrir o script, trocar o nome,
copiar a data, marcar o nono dígito, abrir o WhatsApp, enviar e registrar. Com a
ferramenta, a pessoa só confere. O tempo por aluno caiu para cerca de 15 segundos,
e as trocas de nome e data deixaram de ter erro de digitação.

## Como funciona

```
┌──────────────┐   CDP (Playwright)   ┌──────────────────────┐
│ Janela Tk    │ ───────────────────▶ │ Chrome com o Pacto   │
│ (controle)   │                      │ (sessão própria)     │
└──────┬───────┘                      └──────────────────────┘
       │ whatsapp://send + área de transferência + Enter (pywinauto)
       ▼
┌──────────────┐
│ WhatsApp     │
│ Desktop      │
└──────────────┘
```

- **Pacto (web, Angular):** o Playwright se conecta via CDP a um Chrome aberto com
  `--remote-debugging-port` e um perfil próprio. O login é feito uma vez, à mão,
  porque a tela tem captcha (Cloudflare Turnstile), e fica salvo. A ferramenta não
  tenta contornar o captcha.
- **Link do WhatsApp:** o botão do Pacto chama `window.open(api.whatsapp.com…)`. O
  programa intercepta essa chamada, aproveita o telefone e o texto já montados pelo
  Pacto e descarta a janela.
- **WhatsApp Desktop:** o app ignora o parâmetro `text` do link. Por isso o chat é
  aberto por `whatsapp://send?phone=`, a mensagem é colada da área de transferência
  e enviada com Enter. A janela é localizada pelo processo (`WhatsApp.Root`), não
  pelo título.
- **Pós Venda:** a meta não diz se é boas-vindas ou renovação. O programa lê os
  contratos no perfil do aluno (só leitura): um único contrato é boas-vindas, e com
  contrato anterior é renovação. O tipo de plano sai da duração do contrato.
- **Cartão recusado:** na aba PactoPay do perfil, o programa vê se a cobrança da parcela
  foi recusada. Se foi, usa o script próprio e informa o final do cartão e o motivo.
- **Parcela Vencida:** o vencimento da parcela não aparece na meta. O programa abre
  o perfil do aluno, vai na aba Financeiro (só leitura) e acha a parcela pelo código
  do motivo ("Parc 18526"). O vencimento precisa ser anterior a hoje, e parcelas já
  pagas não são cobradas.

## Segurança

O que está implementado para evitar envios errados:

- conta 3 segundos para cancelar antes de cada envio;
- pausa no primeiro aluno de cada meta nova;
- só cola a mensagem depois de confirmar, pela UI Automation, que a conversa aberta no
  WhatsApp é a do aluno, e confere de novo antes do Enter; número sem WhatsApp não envia;
- pula alunos já atendidos (`.meta-atendida`);
- não manda mensagem de falta para quem já voltou a treinar: só grava o registro;
- não envia sozinho se sobrar um marcador sem trocar no texto (`[Nome]`,
  `VENCIMENTO`, `final 0000`…), se o aluno não tiver telefone ou se a parcela já
  estiver paga;
- metas configuráveis como manuais (`METAS_MANUAIS`), que nunca enviam sozinhas;
- metas que só precisam do registro, sem mensagem (`METAS_SO_REGISTRO`);
- em qualquer erro, para e espera a pessoa, em vez de seguir.

Privacidade (LGPD): nenhum dado de aluno é versionado. O `registro.log` local guarda
só o nome, a matrícula e o telefone parcialmente mascarado, e está no `.gitignore`,
junto com o perfil do Chrome que contém a sessão.

## Uso

Requisitos: Windows, Google Chrome, WhatsApp Desktop logado e Python 3.12+.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

1. `abrir_chrome.bat`: abre o Chrome do programa. Na primeira vez, faça login no Pacto.
2. No Pacto, abra **CRM → Meta diária** e selecione uma meta.
3. `rodar_meta.bat`: abre a janela de controle e começa.

Os ajustes ficam no topo de `meta_diaria.py`: tempo de contagem, pausa entre envios,
metas ignoradas, manuais e só de registro. O `LEIA-ME.txt` tem o passo a passo para
quem vai usar no dia a dia.

## Tecnologias

Python · Playwright (CDP) · pywinauto (UI Automation) · Tkinter · pywin32 (área de transferência)

---

Projeto pessoal, sem vínculo com a Pacto Soluções. "Pacto" e "WhatsApp" são marcas
de seus respectivos donos.
