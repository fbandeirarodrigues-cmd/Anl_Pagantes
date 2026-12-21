# Painel de cobrança – água (Superintendência Leste)

Acompanhamento de cobrança dos clientes que pagaram no mês anterior ao ciclo de faturamento mais recente,
nas zonas 16-SAO GONCALO, 12-MARICA, 9-ITABORAI, 19-TANGUA e 18-SAQUAREMA, cruzado com os pagamentos do mês
do ciclo, a fatura do ciclo e o saldo vencido total (SDC). A data de corte de vencimento é **sempre o dia de hoje**.

## Painel (GitHub Pages, sem dados)
O site (`index.html` + `assets/`) **não contém dados de clientes**. Ao abrir, clique em
**📁 Conectar pasta** e escolha a pasta `OneDrive - AEGEA … \Comercial\12 - HTML\HOST_BASES`
(com as subpastas de arrecadação e faturamento). O painel procura em todas as subpastas:

| Base | Como é reconhecida | Obrigatória |
|---|---|---|
| Arrecadação mensal (`AA.MM - Acomp. de Arrecadação.csv`) | colunas Val. Autenticado + Data Crédito | mês anterior ao ciclo: sim; mês do ciclo: recomendado |
| Fatura de ciclo / prévia de faturamento (`Fatura de ciclo MM-AAAA*.csv`, pode ter vários arquivos por ciclo, ex.: `_401_a_421` e `_65`) | colunas Valor Parcela + Referência de Leitura | sim: o ciclo seguinte ao mês mais antigo da arrecadação |
| Saldo de contas vencido (`Saldo de contas - Vencido.xlsx`, em qualquer subpasta, substituído todo dia) | xlsx numa pasta "SDC…" ou com nome iniciando em "SDC"/"Saldo de contas", com colunas NUM_LIGACAO / Saldo_total | não (sem ela, as seções de SDC somem) |

**Radar** (topo do painel): com os 3 últimos meses de arrecadação (ex.: out, nov e dez parcial), 4 visões em sanfona:
pagou em out e não pagou em nov nem dez (mais prioritário); pagou em out e não pagou em nov; pagou em out e nov e não
pagou em dez; pagou em nov e não pagou em dez. Só entra quem tem débito vencido em aberto (fatura vencida e não paga
ou saldo no Saldo de contas). Cada visão tem busca, filtro de zona e exportação em Excel. As visões andam sozinhas
quando entra um mês novo. Abaixo do radar fica o detalhe da fatura do ciclo (mesmas seções de antes).

No topo aparece um aviso: **verde** quando a arrecadação do mês e o saldo de contas foram atualizados hoje
(data de modificação do arquivo) e **laranja piscando** pedindo atualização quando algum deles é de outro dia.
Havendo mais de um arquivo de saldo, vale o modificado por último; a data do SDC vem do nome (`SDC_AA.MM.DD`) ou da modificação.

Para atualizar: coloque os arquivos novos nas subpastas e clique em **🔄 Atualizar** (ou recarregue a página).
Quando sair a fatura de um novo ciclo, o painel vira o período sozinho. Arquivos repetidos do mesmo mês/ciclo:
vale o modificado por último. A leitura (`assets/bases-brutas.js`) é feita em partes, no navegador; o resultado
fica em cache (IndexedDB) até algum arquivo mudar ou o dia virar.

Alternativas ainda aceitas (se não houver bases brutas): o Excel `Acompanhamento_Cobranca_..._com_SDC.xlsx`
(`assets/bases-excel.js`), `resumo.json` + `data.json` + `sdc.json` ou o HTML independente antigo.

- A leitura é feita no navegador (File System Access API); nada é enviado a servidor.
- A pasta fica lembrada; com "Permitir em todas as visitas" no Chrome/Edge ela abre sozinha.
- Firefox/celular: botão **Modo alternativo** (lê a pasta, não lembra).
- As exportações em Excel são geradas no navegador (`assets/xlsx_mini.js`) e baixadas direto.
- Cores: paleta oficial Águas do Rio (`.claude/skills/cores-aguas`).

**⬇ Baixar HTML independente** (aparece depois de conectar a pasta): gera, no navegador, um único
`.html` (~17 MB) com o painel e os dados atuais embutidos, para enviar a quem não tem acesso à pasta.
Abre com dois cliques, funciona sem internet e mantém filtros, busca e exportação em Excel. É uma foto:
não atualiza sozinho. **Contém dados de clientes**: só compartilhe com quem pode ver.

Teste local: `python -m http.server` na raiz e abra http://localhost:8000 (em `file://` o Chrome não abre pastas).

## Excel
| Entrega | Código | Observação |
|---|---|---|
| `Acompanhamento_Cobranca_Out_x_Nov_2026_com_SDC.xlsx` | `src/excel/build_excel.py` | xlsxwriter, ~140 mil linhas, fórmulas com valor em cache |

```bash
python src/excel/build_excel.py saida.xlsx          # completo (~3 min)
LIGHT=1 python src/excel/build_excel.py leve.xlsx   # sem abas de base, para validar fórmulas
```
Validação: gerar a versão LIGHT com `p_Hoje` fixo (`=DATE(2026,12,1)`), recalcular no LibreOffice e
comparar com os valores em cache (`compara_cache_vs_recalculo.py`). Última validação: 0 diferenças, 0 erros.

## Privacidade
Este repositório é **público**. `data/`, `*.json`, `*.csv`, `*.xlsx`, `*.pkl` e o HTML independente
estão no `.gitignore`. Nunca suba dados de clientes.
