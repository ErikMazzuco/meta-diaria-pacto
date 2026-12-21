@echo off
rem Abre um Chrome separado (perfil proprio) que o programa consegue controlar.
rem Na primeira vez, entre no Pacto nele; o login fica salvo na pasta perfil-chrome.
rem O captcha da Cloudflare pode demorar no primeiro login; e so esperar.
start "" "C:\Program Files\Google\Chrome\Application\chrome.exe" --remote-debugging-port=9222 --user-data-dir="%~dp0perfil-chrome" "https://ui-latest.pactosolucoes.com.br/pt/crm/operacoes/meta-diaria"
