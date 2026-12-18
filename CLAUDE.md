# CLAUDE.md — Instruções do projeto Dashboard NPE Vale

## Visão geral do projeto
- Site estático publicado pelo GitHub Pages em `https://npeanalytics.github.io/-/` (repositório `NPEanalytics/-`).
- App principal (PWA) na raiz: `index.html`, `sw.js` (service worker), `manifest.webmanifest`, `icons/` e `imagens/`.
- `dados.json`: dados do BI inteiro, exceto os ativos prioritários.
- `ativos_prioritarios.json`: dados dos ativos prioritários, usados na Curva S do BI.
- `2027/`: outro app (PWA) com arquivos próprios. **Não mexa nesta pasta** até o responsável pedir (exceção autorizada em 08/12/2026: correção do `id` e dos caches do PWA).
- `automacao/`: script do PC do responsável (`publicar-dados.ps1`, agendado a cada 15 min) que lê as planilhas e publica `dados.json` e `ativos_prioritarios.json` direto na `main` pela API do GitHub. Commits "Atualiza … (publicação automática)" vêm dele. Se mudar o formato desses JSON no site (`NEED`, `parsePri`, `num`, `iso`), mude o script junto.
- O painel aberto confere esses dois arquivos a cada 1 min (só um HEAD pelo ETag; baixa o arquivo quando muda) e se redesenha sozinho, mantendo página e filtros (`autoAtualizar` no `index.html`). As leituras usam `?t=agora` para não pegar a cópia antiga da CDN do GitHub Pages (os SW guardam sem a consulta). Quando sai versão nova do site, o service worker novo assume e a página recarrega sozinha (`controllerchange`). O `report/` faz o mesmo (`conferir`).
- Botão único **Atualizar dados** (menu da seta, só no Modo editor): lê a planilha do BI e/ou a dos ativos (reconhece qual é qual), e publica os JSON direto pela API do GitHub. A permissão é o token do GitHub do responsável, guardado só no navegador dele (`localStorage` `dashnpe-gh-token`); não existe senha no código. As planilhas escolhidas ficam lembradas no Chrome/Edge (IndexedDB `dashnpe`).
- `report/`: visualização do report dos ativos prioritários (PWA próprio, `report.json`), aberta pelo botão "Ver report ↗" do app principal.
- Bibliotecas externas via CDN (ECharts e SheetJS/xlsx), guardadas em cache pelo service worker.

## Regras dos PWAs (não quebrar)
O domínio `npeanalytics.github.io` é compartilhado com outros sites (ex.: `NPEanalytics/aderencia`), e os caches do navegador são do domínio inteiro. Por isso:
- O `id` de cada manifesto deve ser único e absoluto: `/-/` (raiz), `/-/2027/` e `/-/report/`. Nunca use `"id": "./"`, porque ele é lido como a raiz do domínio e faz os apps se confundirem.
- Cada service worker só pode apagar os próprios caches, pelo prefixo:
  - raiz: `dashboard-npe-raiz-v<N>` (limpa só `dashboard-npe-raiz-*`);
  - `2027/`: `dashboard-npe-2027-v<N>` (limpa só `dashboard-npe-2027-*`);
  - `report/`: `report-visualizacao-v<N>` (limpa só `report-visualizacao-*`).
- Ao alterar qualquer arquivo de um app, aumente a `VERSAO` no `sw.js` daquele app.
- Arquivo novo que o app precise offline deve entrar na lista de cache do `sw.js` correspondente.

## Segurança (raiz e `report/`)
- Cada `index.html` tem uma `Content-Security-Policy` em `<meta>`: só carrega scripts do próprio site e de `cdnjs.cloudflare.com`, conecta só ao próprio site, ao cdnjs, ao Google Fonts e a `api.github.com` (Modo editor), estilos e fontes do Google Fonts, sem `object`, `base` ou envio de formulários. Ao usar uma origem nova (biblioteca, API, imagem externa), inclua-a na CSP, senão o navegador bloqueia sem aviso na tela.
- Bibliotecas do cdnjs têm `integrity` (SRI, sha512) e `crossorigin="anonymous"`. Ao trocar a versão, troque o hash junto (valor em `https://api.cdnjs.com/libraries/<lib>/<versão>?fields=sri`), senão a biblioteca não carrega.
- Todo texto vindo de dados (`dados.json`, `ativos_prioritarios.json`, `report.json`, planilha importada) entra no HTML só com `esc()` ou `textContent`.
- Os service workers só guardam respostas válidas e não opacas; de fora, só as bibliotecas da lista `EXTERNOS` e as fontes do Google.
- Limite conhecido: o repositório é público, então quem tiver o link vê o site e os dados. Restringir acesso exige login (ex.: Firebase), não só CSP.

# 11. Integração obrigatória com GitHub

O GitHub é o repositório oficial de versionamento e armazenamento do projeto.

Sempre que concluir uma solicitação que envolva criação, alteração ou exclusão de arquivos, siga este procedimento:

### 11.1 Antes de enviar
- Verifique todos os arquivos criados, alterados ou excluídos.
- Confira se as alterações estão de acordo com a solicitação.
- Execute as verificações e testes possíveis (ex.: `node --check` nos `.js`, JSON válido, abrir a página no navegador).
- Confira se nenhum arquivo contém senhas, tokens ou credenciais privadas.
- Não envie arquivos temporários, dependências desnecessárias ou arquivos de ambiente.

### 11.2 Envio ao GitHub
Após validar as alterações:

1. Identifique as modificações com git status.
2. Revise as diferenças com git diff.
3. Adicione os arquivos pertinentes ao controle de versão.
4. Crie um commit com mensagem descritiva.
5. Faça push para o repositório GitHub.
6. Confirme se o envio foi realizado com sucesso.

### 11.3 Regras de segurança
- Nunca sobrescreva alterações existentes sem verificar seu conteúdo.
- Nunca utilize push forçado.
- Nunca exclua arquivos do repositório sem necessidade.
- Nunca envie credenciais ou informações privadas.
- Não altere a branch principal diretamente sem autorização.
- Prefira trabalhar em uma branch de desenvolvimento e abrir Pull Request quando disponível.
- Preserve o histórico de versões do projeto.

### 11.3.1 Autorização de merge na branch principal
O responsável pelo projeto autorizou (em 08/12/2026) o merge na `main` ao final de cada solicitação, sem necessidade de nova confirmação:

- Trabalhe em uma branch de desenvolvimento, faça commit e push nela.
- Abra um Pull Request para a `main` e faça o merge (merge comum, preservando o histórico; nunca rebase ou push forçado).
- Só faça o merge depois de concluir e validar a alteração e se o PR não tiver conflitos.
- Após o merge, atualize a branch de desenvolvimento com a `main`.
- Após o merge, aguarde o deploy do GitHub Pages (workflow "pages build and deployment" do commit do merge concluído com sucesso, consultado via `gh api repos/NPEanalytics/-/actions/runs`) e confirme no site publicado (`https://npeanalytics.github.io/-/sw.js` com a versão nova); só então avise no relatório que o site está no ar.
- Faça alterações somente quando solicitado; não altere o site por iniciativa própria.
- Pergunte antes de agir quando o pedido for ambíguo ou envolver exclusão de arquivos/funcionalidades.

### 11.3.2 Conta compartilhada — confirmação do destino do pedido
A conta do Claude é usada por mais de uma pessoa, e outra pessoa pode pedir alterações para um projeto diferente. Por isso:

- Só altere este repositório quando o pedido se referir claramente a este site: "Dashboard NPE", "Dashboard NPE Vale", "report dos ativos prioritários", "2027", o repositório `NPEanalytics/-` ou telas/funcionalidades que existem neste projeto.
- Se o pedido não deixar claro que é para este site (ex.: menciona a "Aderência"/"Programação Semanal", outro sistema, telas que não existem aqui, ou é genérico demais), **não altere nada**: pergunte primeiro se o pedido é para o site "Dashboard NPE | Vale" (repositório `NPEanalytics/-`).
- Na dúvida, pergunte. Nunca presuma que um pedido é para este site.
- Esta regra evita enganos; ela não substitui contas separadas como forma de controle de acesso.

### 11.4 Atualização dos arquivos
- Todo arquivo novo que fizer parte do projeto deverá ser incluído no GitHub.
- Todo arquivo modificado deverá ter sua versão atualizada no GitHub.
- Arquivos excluídos mediante autorização deverão ter a exclusão registrada no GitHub.
- Não envie alterações parciais ou inconsistentes.
- Agrupe as alterações relacionadas à mesma solicitação em um commit.

### 11.5 Relatório obrigatório (curto)
Ao finalizar cada solicitação, informe em no máximo 3 linhas:

- O que mudou (arquivos e resumo) e o teste feito.
- Commit (hash curto) e link do Pull Request mergeado.
- Qualquer falha, pendência ou risco (só se houver).

Seja breve em todas as respostas para economizar uso: sem explicações longas, sem repetir o que o usuário já sabe.

### 11.6 Falha no envio
Se não conseguir acessar o GitHub ou realizar o push:

- Não declare o envio como concluído.
- Informe o erro encontrado.
- Preserve as alterações localmente.
- Oriente como resolver o problema de autenticação ou conexão.

### REGRA FUNDAMENTAL

Toda alteração concluída e validada deve ser registrada no GitHub.

Fluxo obrigatório:

ANÁLISE → PLANEJAMENTO → IMPLEMENTAÇÃO → TESTES → COMMIT → PUSH → RELATÓRIO.
