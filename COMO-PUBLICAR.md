# Inscrição de Crisma: como funciona e como atualizar

## Como funciona
- Cada inscrição vira **uma linha na planilha** e **uma pasta** no Drive:
  `Inscrições Crisma / <Comunidade> / <Nome - Protocolo> /` com a ficha em **Docs** (editável) e em **PDF**.
- Para corrigir: altere a linha na planilha e marque **Refazer ficha**. O Docs e o PDF são refeitos.
- Para apagar a ficha de alguém: marque **Apagar ficha** na linha. A pasta da pessoa (Docs e PDF) vai para a lixeira do dono do script por 30 dias; os dados continuam na planilha e no backup.
  Edições feitas direto no Docs se perdem ao refazer; os campos da paróquia (padrinho, catequista…) ficam na planilha.
- Comunidades: aba **Comunidades** da planilha, uma por linha. O site lê essa lista.

## Atualizar o script (automático)
A cada alteração em `Code.gs`, `ficha.js` ou `apps-script/` na branch `main`, o GitHub Actions
(`.github/workflows/deploy-apps-script.yml`) envia o código ao Apps Script e atualiza a
implantação que já existe. A URL `/exec` do `index.html` não muda.
Dá para fazer pelo celular: altere o arquivo no GitHub (ou peça ao Claude) e faça o commit na `main`.
Para ver se deu certo: aba **Actions** do repositório.

Se a mudança usar uma permissão nova do Google (ex.: gatilho, Docs, e-mail), abra o editor
do Apps Script uma vez e rode **setup** para autorizar.

### Configurar uma vez (no computador)
1. Ative a **Google Apps Script API** em https://script.google.com/home/usersettings
2. Instale e entre: `npm i -g @google/clasp@3.4.1` e `clasp login` (use a conta dona do script).
3. Descubra o projeto certo: `clasp list` mostra os IDs. Depois `clasp deployments <scriptId>`
   tem que listar o ID que está na `SCRIPT_URL` do `index.html` (o trecho entre `/s/` e `/exec`).
4. No GitHub, em **Settings > Secrets and variables > Actions** (ou pelo `gh`):
   ```
   gh secret set CLASPRC_JSON -R Wedson-Martins/crisma-sao-jose < ~/.clasprc.json
   gh variable set SCRIPT_ID -R Wedson-Martins/crisma-sao-jose --body "<scriptId>"
   gh variable set DEPLOYMENT_ID -R Wedson-Martins/crisma-sao-jose --body "<deploymentId>"
   ```
   O `~/.clasprc.json` dá acesso à sua conta Google: nunca coloque no código nem cole em chat.
   Para cortar o acesso: https://myaccount.google.com/permissions (remova o "clasp").
5. Teste: **Actions > Implantar script do Google > Run workflow**.

### Manual (se precisar)
1. script.google.com > projeto > cole `Code.gs` e `ficha.js` (ou `google/TUDO.gs`, que junta os dois). Salve.
2. Rode **setup**.
3. **Implantar > Gerenciar implantações > editar > Nova versão**. Assim a URL continua a mesma.

## Testar
Rode **testar** no editor: cria a pasta "Maria de Teste" com Docs e PDF.
