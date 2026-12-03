# Painel de cobrança – água (Fatura 11/26)

Acompanhamento de cobrança de clientes que pagaram em outubro/2026 nas zonas
16-SAO GONCALO, 12-MARICA, 9-ITABORAI, 19-TANGUA e 18-SAQUAREMA, cruzado com os
pagamentos de novembro (até 30/11), a fatura do ciclo 11/2026 e o saldo vencido
total (SDC de 01/12/2026). Data de referência ("hoje") da análise: 01/12/2026.

## Painel (GitHub Pages, sem dados)
O site (`index.html` + `assets/`) **não contém dados de clientes**. Ao abrir, clique em
**📁 Conectar pasta** e escolha a pasta (PC ou OneDrive/SharePoint) que tem o Excel
`Acompanhamento_Cobranca_Out_x_Nov_2026_com_SDC.xlsx` (gerado por `src/excel/build_excel.py`).
Pasta em uso: `OneDrive - AEGEA … \Comercial\12 - HTML\HOST_BASES\HTML_ANL_PG`.

O painel lê o Excel no navegador (`assets/bases-excel.js`, em partes, sem carregar tudo na memória) e
calcula indicadores e listas a partir das abas *Acompanhamento*, *Lista de Cobrança* (bairro, endereço,
entrega) e *Base Out (Fechado)* (classificação). A primeira leitura leva poucos segundos; depois os dados
ficam guardados no navegador (IndexedDB) até o arquivo mudar. Validado: os números batem 100% com o painel v6.

Alternativas aceitas na pasta: `resumo.json` + `data.json` + `sdc.json` (ver `docs/DADOS.md`) ou o HTML
independente antigo. O CSV "Fatura de ciclo 11-2026" não é necessário (o Excel já tem esses dados).
Os arquivos podem estar em subpastas (até 6 níveis).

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
