# Inscrição de Crisma: como funciona e como atualizar

## Como funciona
- Cada inscrição vira **uma linha na planilha** e **uma pasta** no Drive:
  `Inscrições Crisma / <Comunidade> / <Nome - Protocolo> /` com a ficha em **Docs** (editável) e em **PDF**.
- Para corrigir: altere a linha na planilha e marque **Refazer ficha**. O Docs e o PDF são refeitos.
  Edições feitas direto no Docs se perdem ao refazer; os campos da paróquia (padrinho, catequista…) ficam na planilha.
- Comunidades: aba **Comunidades** da planilha, uma por linha. O site lê essa lista.

## Atualizar o script (sempre pelo computador)
1. script.google.com > projeto > apague o `Code.gs` e cole `google/TUDO.gs`. Salve.
2. Rode **setup** (pode pedir autorização de novo).
3. **Implantar > Nova implantação > App da Web** (Executar como: Eu; Acesso: Qualquer pessoa).
4. Coloque a URL `/exec` nova em `SCRIPT_URL` no `index.html`.

## Testar
Rode **testar** no editor: cria a pasta "Maria de Teste" com Docs e PDF.
