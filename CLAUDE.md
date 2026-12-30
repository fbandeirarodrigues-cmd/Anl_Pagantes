# Contexto para o Claude Code

Projeto de cobrança de água (ver README.md, docs/REGRAS.md, docs/DADOS.md). Idioma: português do Brasil.

## Painel (index.html, publicado no GitHub Pages)
- Repositório PÚBLICO: o HTML não pode ter nenhum dado (nem agregados, nem nomes do Top 10).
  Tudo vem da pasta conectada (HOST_BASES). Fonte principal (v10): bases brutas lidas por `assets/bases-brutas.js`
  (arrecadação mensal CSV, vários arquivos por mês somados, ex. R1 + R4; Fatura de ciclo CSV; SDC opcional; reconhecidas pelo cabeçalho;
  base de matrículas opcional, "Base_Mat*.xlsx" ou pasta com "Matrículas" no nome; arquivos reconhecidos pelo nome/cabeçalho em qualquer subpasta). Filtro: Superintendência Leste (pela base de matrículas; sem ela, pelas 5 zonas); chave = ligação (nome diferente → `tt`, aviso de troca de titular); hoje = data do dia; períodos em `D.per`
  aplicados por `aplicaPer` nos `[data-p]`; sem SDC → `body.semsdc`.
  Aviso de atualização no topo (`#atual`, `avisoAtual()` a partir de `D.per.arqs`: arr/fat/sdc): verde = 3 bases de hoje, laranja piscando = desatualizadas.
  Sanfonas (v22): `poeTg()` põe o botão de abrir/fechar (`.tg`, tooltip em CSS) em todo `details.accs>summary`; no radar o `.acts` do summary já traz Excel + `TG()` (clique no Excel usa preventDefault para não abrir/fechar).
  Radar (v12, visões exclusivas na v23): `resumo.R` (meses, refs, views {id, nome, pat, desc, ex, exN}, rows com bit `b` da visão e `pm` dos meses pagos), desenhado por `usarRadar`: cards seletores (v41, `RSEL` em localStorage `anl_rsel`) + uma lista só com o Top 10 por `ft` da visão escolhida, e `R.rec` (coorte de recuperação) no Sankey de `drawRec`.
  Janela = 3 últimos meses de arrecadação (v44: ou a escolhida no botão 📅 `#jBtn`/`#dlgJan`, `montar(..., {fim})`, `anl_fim`; vazio = mais recente; janela passada sem SDC); detalhe do ciclo usa B = mês de comparação (padrão: o mais antigo da janela; escolhido no seletor `#segBase`, `montar(..., {base})`, `per.bases`/`per.base`), C = B + 1. O radar não depende de B (REFS a partir de W[0] + 1). Regras em docs/REGRAS.md.
  Abas (v24; menu lateral com ícones na v31, skill menu-lateral: fixo à esquerda a partir de 900 px, barra no topo no celular): `#abas` + `main .aba[data-aba]` (radar, rec, det, par), `mostraAba()`; cada aba abre com uma faixa `.intro`. Cache IndexedDB por mês: slot `bb:<base>`.
  Fonte secundária: o Excel do acompanhamento, lido por `assets/bases-excel.js`
  (colunas da aba Acompanhamento pela posição gravada em build_excel.py: B lig, C cliente, D zona, S VL_FAT,
  T venc, U conclusão, W situação, X pago, Y saldo, Z dias, AC sit. lig., AD categoria, AE..AJ SDC; o cabeçalho
  dessa aba está deslocado a partir de X, não usar o cabeçalho). Se mudar o layout do Excel, ajustar aqui.
  Alternativas: `resumo.json` (D, SD) + `data.json` + `sdc.json`, ou o HTML independente antigo.
- Pasta: `assets/pasta-conectada.js` (skill `conectar-pasta`), escopo `anl_pagantes_cobranca`.
- Padrão institucional (cores, ícones, grafismos): skill `padrao-aegea` (Azul Mar `#0027BD`, Turquesa Rio `#17E3CB`; ícones SVG em `assets/padrao-aegea/icones/`). Consultar SEMPRE que for escolher cor ou ícone; vale sobre a `cores-aguas`.
- Cores e fontes dos painéis existentes: skill `cores-aguas` (marinho = principal, laranja = alerta, ciano = ativo; IBM Plex Sans / Condensed).
  Os tokens antigos (--b900, --b700...) são apelidos da paleta no `:root`.
- Seções em acordeão (`details.accs`) fechadas por padrão, com título + resumo de uma linha.
- Excel do painel: `assets/xlsx_mini.js` + download direto (sem CDN).
- HTML independente (`gerarIndep`): busca `index.html` + `assets/xlsx_mini.js` do site, embute o xlsx_mini e os dados em
  `window.__PAINEL_INDEP__` no lugar das tags de pasta-conectada.js, bases-excel.js e bases-brutas.js (as 4 tags `<script src="assets/X.js?v=N">`,
  achadas por regex; ao mudar um asset, subir o `?v=` das 4 para o navegador não usar o cache). Com `__PAINEL_INDEP__` a página abre direto, sem botões de pasta.
  Dentro do `<script>` principal, escrever `<\/script>` (nunca `</script>` literal).

## Cache do navegador
- Os dados calculados ficam em IndexedDB com chave que inclui a versão do formato (`"bbN"` em `assinatura()` de `bases-brutas.js`; `'v1'` em `doExcel`). Ao mudar o que `montar()` devolve, SUBIR esse número, senão o painel online continua mostrando o resultado antigo (foi o que escondeu o tooltip do Sankey na v18).

## Excel (src/excel)
- xlsxwriter com `constant_memory=True` → escrever linhas SEMPRE em ordem crescente por aba.
- Fórmulas com valor em cache; validar com a versão LIGHT + recalc + comparação.

## Regras
- Nunca commitar dados de clientes.

## Pendências
- `prepara_dados.py`: gerar pickles, `data.json`, `sdc.json` e `resumo.json` a partir dos originais (docs/DADOS.md).
