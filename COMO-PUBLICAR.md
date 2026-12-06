# Inscrição de Crisma: como colocar no ar

Leva uns 15 minutos e tudo é gratuito.

## 1. Google (planilha, PDF e e-mail)
1. Abra script.google.com e clique em **Novo projeto**.
2. Cole o conteúdo de `google/TUDO.gs` no arquivo `Code.gs` (é um arquivo só).
   Faça pelo computador: no celular o editor do Google estraga o código colado.
4. Escolha a função `setup` no topo, clique em **Executar** e autorize. A pasta e a planilha aparecem no seu Drive.
5. Clique em **Implantar** > Nova implantação > App da Web.
   - Executar como: **Eu**. Quem pode acessar: **Qualquer pessoa**.
6. Copie a URL que termina em `/exec`.

## 2. Página (GitHub Pages)
1. Crie um repositório **público**, por exemplo `crisma-sao-jose`, e envie `index.html`, `ficha.js` e a pasta `img/`.
2. No `index.html`, cole a URL `/exec` em `SCRIPT_URL` e ajuste a lista `COMUNIDADES`.
3. No repositório: Settings > Pages > Branch `main` > Save.
4. No `Code.gs`, preencha `SITE_URL` com o link do Pages e `EMAIL_SECRETARIA`.
   Depois disso, faça **Implantar > Gerenciar implantações > Editar > Nova versão**.

## 3. Testar
Rode a função `testar` no Apps Script. Uma ficha de exemplo vai para a pasta e para o seu e-mail.

## Depois do aval
Preencha `CREDITO` no `index.html` para o rodapé "Desenvolvido por…".
