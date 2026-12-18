# Painel de aplicativos (app instalável)

App (PWA) que abre o Painel de aplicativos em tela cheia. O painel roda no Google Apps Script
(pasta `apps-script/`) e os dados ficam numa planilha do Google Drive do dono. Entrar exige um
código de 6 dígitos enviado ao e-mail do dono. Este repositório não guarda dados nem chaves.

## Ativar o painel (uma vez)
1. Em script.google.com, crie um projeto "Painel de aplicativos".
2. Cole `apps-script/Code.gs` no arquivo Código.gs e crie o arquivo HTML `Index` com `apps-script/Index.html`.
3. Rode a função `configurar` e autorize. Ela cria a planilha.
4. Implantar > Nova implantação > App da Web. Executar como: Eu. Quem pode acessar: Qualquer pessoa.
5. Copie o link que termina em `/exec`.

## Instalar no Android
Abra https://kimuraal.github.io/painel-aplicativos/ no Chrome, cole o link `/exec` na primeira vez,
toque nos 3 pontos e em "Instalar app" (ou "Adicionar à tela inicial").

## iPhone
Abra no Safari, toque em Compartilhar e em "Adicionar à Tela de Início".
