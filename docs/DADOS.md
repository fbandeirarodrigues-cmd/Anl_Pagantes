# Dados de entrada (NÃO versionados)

Arquivos originais enviados:
- Acomp. de Arrecadação R1 - Fechado outubro.csv
- Acomp. de Arrecadação R1_30.11.csv
- Fatura de ciclo 11-2026.csv
- Comparativo_Arrecadacao_Out_x_Nov_2026.xlsx (planilha ajustada pelo usuário, aba Acompanhamento)
- SDC_26.12.01_vencido.xlsx (695.131 linhas; colunas NUM_LIGACAO, Contas_por_cliente, SumVALOR_MULTA, SumVALOR_JUROS, Saldo_total)

`build_excel.py` lê pickles intermediários criados em sessões anteriores, ainda SEM script no repositório:
- `u3.pkl`: base (140.647 linhas, mesma ordem do Acompanhamento) + colunas do SDC (sd, nc, mu, ju)
- `user_acomp.pkl`: linhas originais da aba Acompanhamento do usuário (23 colunas)
- `sdc_base.pkl`: SDC filtrado nas ligações da base (aba "Base SDC (vencido)")
- Também `data.json` (15.063 vencidas) e `sdc.json` (66.150 com saldo) do painel.
TAREFA PENDENTE: escrever `prepara_dados.py` que gere esses arquivos a partir dos originais.

## Arquivos que o painel lê da pasta conectada
- `resumo.json`: `{"D": {...}, "SD": {...}}` — os mesmos objetos que ficavam embutidos no HTML antigo
  (`const D=` com hoje, n, fat, nV, sV, nA, sA, nH, sH, nQ, grande, status[], faixa[], perfil[], zona[];
  `const SD=` com n, v, k, prev, prevV, fx[], ck[], top[]).
- `data.json`: lista de vencidas (campos l, c, z, k, cl, b, a, s, e, q, f, p, y, v, d, sd, nc, mu, ju, x, ck).
- `sdc.json`: lista com saldo SDC (campos l, c, z, k, s, t, f, v, y, sd, nc, mu, ju, x, ck), ordenada do maior saldo.
- Alternativa: o HTML independente gerado pelo antigo `montar_standalone.py` (contém D, SD, DATA e DATA2).

## Fonte do painel (v8)
O painel calcula `D`, `SD`, `data.json` e `sdc.json` direto do Excel do acompanhamento (`assets/bases-excel.js`):
Acompanhamento (base completa e SDC), Lista de Cobrança (bairro, endereço, situação da entrega) e
Base Out (Fechado) (classificação). Usa os valores calculados guardados no Excel (cache das fórmulas):
se o arquivo for salvo por um programa que não grava esses valores, abra e salve no Excel antes.

## Fonte do painel (v10): bases brutas na pasta HOST_BASES
`assets/bases-brutas.js` reconhece os arquivos pelo cabeçalho (não pelo nome):
- Arrecadação (CSV `;`, windows-1252): Ligação, Nome Cliente, Zona, Situação, Val. Autenticado, Data Crédito,
  Mês/Ano Ref., Tipo, Vencimento, Classificação. O mês do arquivo é a moda da Data Crédito (ou `AA.MM` do nome).
  O mês pode ter vários arquivos (ex.: "26.12 - Acomp. de Arrecadação R1" e "... R4"): todos são somados.
- Base de matrículas (opcional, xlsx com nome iniciando em "Base_Mat" ou numa pasta com "Matrículas" no nome): NUM_LIGACAO,
  SUPERINTENDENCIA, CIDADE. Com ela, a Leste é decidida pela ligação (SUPERINTENDENCIA = LESTE), o que inclui clientes
  da Leste que pagam pela arrecadação de outra regional (R4); ligação fora da base cai na regra das 5 zonas.
  A zona exibida passa a ser a CIDADE da base.
- Fatura de ciclo (CSV UTF-8 com `sep=;`): Ligação, Nome Cliente, Valor Parcela (somado por ligação), Data de
  Vencimento (maior), Referência de Leitura (define o ciclo), Situação da Ligação, Categoria, Bairro, Endereço, Entrega.
- Saldo de contas / SDC (xlsx em qualquer subpasta — "Saldo de contas - Vencido.xlsx", substituído todo dia, aba Query1 com
  linha de total na 2ª linha, ignorada — ou xlsx com nome iniciando em "SDC"/"Saldo de contas", ou CSV): NUM_LIGACAO, Contas_por_cliente, SumVALOR_MULTA, SumVALOR_JUROS,
  Saldo_total. A data do SDC vem do nome (`SDC_AA.MM.DD`) ou, sem data no nome, da modificação do arquivo.
- Aviso de atualização: compara a data de modificação da arrecadação mais recente e do saldo de contas com hoje.
