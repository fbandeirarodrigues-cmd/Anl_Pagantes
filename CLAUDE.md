# Contexto para o Claude Code

Projeto de cobrança de água (ver README.md, docs/REGRAS.md, docs/DADOS.md). Idioma: português do Brasil.

## Painel (index.html, publicado no GitHub Pages)
- Repositório PÚBLICO: o HTML não pode ter nenhum dado (nem agregados, nem nomes do Top 10).
  Tudo vem da pasta conectada. Fonte principal: o Excel do acompanhamento, lido por `assets/bases-excel.js`
  (colunas da aba Acompanhamento pela posição gravada em build_excel.py: B lig, C cliente, D zona, S VL_FAT,
  T venc, U conclusão, W situação, X pago, Y saldo, Z dias, AC sit. lig., AD categoria, AE..AJ SDC; o cabeçalho
  dessa aba está deslocado a partir de X, não usar o cabeçalho). Se mudar o layout do Excel, ajustar aqui.
  Alternativas: `resumo.json` (D, SD) + `data.json` + `sdc.json`, ou o HTML independente antigo.
- Pasta: `assets/pasta-conectada.js` (skill `conectar-pasta`), escopo `anl_pagantes_cobranca`.
- Cores e fontes: skill `cores-aguas` (marinho = principal, laranja = alerta, ciano = ativo; IBM Plex Sans / Condensed).
  Os tokens antigos (--b900, --b700...) são apelidos da paleta no `:root`.
- Seções em acordeão (`details.accs`) fechadas por padrão, com título + resumo de uma linha.
- Excel do painel: `assets/xlsx_mini.js` + download direto (sem CDN).
- HTML independente (`gerarIndep`): busca `index.html` + `assets/xlsx_mini.js` do site, embute o xlsx_mini e os dados em
  `window.__PAINEL_INDEP__` no lugar das tags de pasta-conectada.js e bases-excel.js (as 3 tags precisam continuar
  com esse texto exato). Com `__PAINEL_INDEP__` a página abre direto, sem botões de pasta.
  Dentro do `<script>` principal, escrever `<\/script>` (nunca `</script>` literal).

## Excel (src/excel)
- xlsxwriter com `constant_memory=True` → escrever linhas SEMPRE em ordem crescente por aba.
- Fórmulas com valor em cache; validar com a versão LIGHT + recalc + comparação.

## Regras
- Nunca commitar dados de clientes.

## Pendências
- `prepara_dados.py`: gerar pickles, `data.json`, `sdc.json` e `resumo.json` a partir dos originais (docs/DADOS.md).
