# Publicação automática dos dados do Dashboard NPE Vale

Um agendamento no seu PC confere as planilhas a cada 15 minutos. Quando uma delas foi salva com mudanças, ele gera o `dados.json` e o `ativos_prioritarios.json` (no mesmo formato do botão Exportar do site) e envia para o GitHub. O site se atualiza sozinho, inclusive para quem estiver com o painel aberto.

Precisa de: Windows e o PC ligado, com você logado. Não precisa abrir o Excel: o script lê o arquivo `.xlsx`/`.xlsm` direto.

## Configurar (uma vez)

1. **Crie um token do GitHub** em <https://github.com/settings/personal-access-tokens/new>:
   - Resource owner: `NPEanalytics`
   - Repository access: *Only select repositories* → `NPEanalytics/-`
   - Permissions → Repository → **Contents: Read and write**
   - Expiration: até 1 ano (anote a data: quando vencer, repita este passo e o 3)
   - Se a organização pedir aprovação do token, um dono da `NPEanalytics` precisa aprovar em <https://github.com/organizations/NPEanalytics/settings/personal-access-token-requests>. Enquanto não aprovar, a publicação dá erro 403.
2. Baixe para uma pasta do PC os dois arquivos desta pasta: `publicar-dados.ps1` e `configurar.cmd`.
3. Dê dois cliques em `configurar.cmd` e:
   - escolha a planilha do BI (abas Execucao Diaria, Wrench Time, Efetivo...);
   - escolha a planilha dos ativos prioritários (uma aba por ativo);
   - cole o token (ele não aparece na tela e fica criptografado só para o seu usuário neste PC).
4. Ao final ele faz um teste sem publicar nada e mostra quantas linhas leu de cada aba. Confira com o site.

A partir daí, é só salvar a planilha. Em até 15 minutos o site recebe os dados.

## Comandos úteis (PowerShell, na pasta `%LOCALAPPDATA%\DashboardNPE`)

| O que | Comando |
|---|---|
| Publicar agora, mesmo sem mudança | `powershell -ExecutionPolicy Bypass -File publicar-dados.ps1 -Forcar` |
| Só gerar os arquivos para conferir | `powershell -ExecutionPolicy Bypass -File publicar-dados.ps1 -Teste` |
| Desligar e apagar token e configuração | `powershell -ExecutionPolicy Bypass -File publicar-dados.ps1 -Remover` |

- Histórico do que foi feito: `%LOCALAPPDATA%\DashboardNPE\publicar.log`.
- A planilha é copiada antes de ser lida: pode estar aberta no Excel, e o original nunca é alterado.
- Se faltar uma aba na planilha do BI, nada é publicado e o motivo vai para o log.
- Para trocar as planilhas ou o token, rode `configurar.cmd` de novo. Com as mesmas planilhas, ele não publica de novo o que já está no site.
- A automação roda oculta (por um pequeno `rodar-oculto.vbs`): nenhuma janela aparece a cada 15 minutos.
