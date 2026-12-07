---
name: "cores-aguas"
description: Paleta de cores oficial dos painéis e relatórios da Águas do Rio (Relatório Executivo, painel de Faturamento, One page, cores de estado, gráficos e o print de 21/10). Use esta skill sempre que for criar ou ajustar qualquer painel HTML, planilha Excel, apresentação PowerPoint, documento Word, gráfico ou relatório para a Águas do Rio ou para a Superintendência Interior, mesmo que o usuário não peça as cores de forma explícita. Use também quando o usuário mencionar "cores águas", "paleta Águas do Rio", "padrão visual", "cores do painel", "cores do relatório", "One page" ou pedir que algo fique "com a cara do painel".
---

# Cores Águas

> Para cores e ícones de elementos novos, consulte antes a skill `padrao-aegea` (padrão institucional da empresa: Azul Mar `#0027BD`, Turquesa Rio `#17E3CB`, ícones Aegea). Em conflito, o padrão institucional vale; esta paleta continua descrevendo o que os painéis já existentes usam.

Paletas tiradas de dois guias do usuário: `padrao-visual-paineis.md` (padrão dos painéis — Águas do Rio · Relatório Executivo) e `config_sharepoint_paleta.md` (painel `analise-faturamento-agua-esgoto`, versão v119-20261021).

Use as cores **exatamente** como estão aqui. Não invente tons novos; se faltar uma cor para algum uso, escolha a mais próxima destas tabelas e diga ao usuário qual foi usada.

## Qual paleta usar

| Entrega | Paleta |
|---|---|
| Painel HTML (cabeçalho, abas, fundo) | 1. Casca do site |
| Cartões, tabelas, KPIs, relatório | 2. Painel e relatório |
| Situações, células negativas, selos | 3. Cores de estado |
| Gráficos | 4. Gráficos |
| Folha resumo de uma página | 5. One page |
| Barras "Parcial" × "Meta final do mês" | 6. Print de 21/10 |
| Excel, PowerPoint e Word | Paleta 2 + 3 + 4 (veja "Aplicar fora do HTML") |

Regra de significado, vale em todas: **marinho = principal / positivo · laranja = negativo / alerta · ciano = aba ativa**.

## 1. Casca do site (cabeçalho, abas, fundo)

| Token | Cor | Uso |
|---|---|---|
| `--navy` | `#102840` | início do degradê do cabeçalho, botão principal |
| `--blue` | `#176b9c` | texto da aba ativa, links, hover do botão principal |
| `--cyan` | `#16a5b8` | sublinhado da aba ativa, barra de progresso |
| `--ink` | `#1f2d3d` | texto padrão |
| `--muted` | `#64748b` | texto secundário, abas inativas |
| `--line` | `#dbe4ec` | bordas e divisórias |
| `--bg` | `#f3f6f9` | fundo da página |

- Degradê do cabeçalho do site: `linear-gradient(120deg, #102840, #174f70)`.
- Degradê do cabeçalho "Águas do Rio · Relatório Executivo" (relatório): `linear-gradient(135deg, #0b2447 0%, #14375e 60%, #1b4a76 100%)`, texto `#FFFFFF`.
- Texto auxiliar no cabeçalho: eyebrow `#9fe1e7`, rótulos de filtro `#c8d6e5`, status `#bfe0eb`.
- Barra de progresso: degradê `#16a5b8 → #7ee0bc`; etapa em andamento `#ffd166`; etapa concluída `#7ee0bc`.
- Nuvem de sincronização: salvo `#86efac`, não salvo `#fca5a5`.
- Botões e filtros sobre o cabeçalho: fundo `rgba(255,255,255,.12)` (hover `.22`), borda `rgba(255,255,255,.3)`; selo de versão `rgba(255,255,255,.16)` com borda `rgba(255,255,255,.4)`.

## 2. Painel e relatório (cartões, tabelas, KPIs)

O guia de padrão visual traz dois valores em alguns tokens. O **primeiro é o principal** (é o mesmo do painel de faturamento atual); o segundo é a variante usada em partes do guia.

| Token | Principal | Variante | Uso |
|---|---|---|---|
| `--preto` | `#05050D` | `#1f2d3d` | valores e texto forte |
| `--marinho` | `#1A2740` | `#102840` | títulos, cabeçalho de tabela, borda superior dos KPIs, positivo |
| `--azul` | `#394D73` | `#176b9c` | azul secundário, sub-cabeçalho de tabela, mês selecionado |
| `--azul-claro` | `#49668C` | `#64748b` | notas, rótulos de KPI, marcadores |
| `--cinza` | `#F2F2F2` | `#f3f6f9` | fundo |
| `--linha` | `#dbe4ec` | — | bordas |
| `--tint` | `#e7f0f6` | — | linha de total, hover de linha, faixas de título |
| `--zebra` | `#f7fafc` | — | linhas pares das tabelas |
| `--laranja` | `#E8710A` | — | negativo / alerta (bordas, ícones, barras) |
| `--laranja-texto` | `#C2560C` | — | texto negativo, botão "Limpar" |

Outros tons usados no painel: caixas de KPI de seção `#f8fafc`; item de lista em hover `#f2f8fc`; lembrete de campo vazio `#94a3b8`; número negativo em linha de total com hover `#FFB37A`.

## 3. Cores de estado

| Situação | Fundo | Texto |
|---|---|---|
| Célula negativa (estilo Excel) | `#FFC7CE` | `#9C0006` |
| Valor negativo em texto | — | `#C2560C` |
| Liberado / OK | `#dcfce7` | `#166534` |
| Em análise / atenção (e filtro ligado) | `#ffedd5` (borda `#f59e0b`) | `#9a3412` |
| Célula editável | `#FFF8E1` (contorno tracejado `#E0C070`) | — |
| Selo "Água" | `#e0f2fe` | `#075985` |
| Selo "Esgoto" | `#ede9fe` | `#5b21b6` |
| Selo informativo (ex.: "Histórico") | `#e0e7ff` | `#3730a3` |
| Aviso flutuante (toast) | `#1A2740` (erro `#9a3412`) | `#FFFFFF` |

## 4. Gráficos

| Elemento | Cor |
|---|---|
| Mês anterior | `#A7B5CB` |
| Mês atual | `#1A2740` |
| Negativo / alerta (ex.: variação acima de ±40%) | `#E8710A` |
| Tooltip | fundo `#05050D` (ou `#1A2740`), borda `#394D73`, texto `#FFFFFF` |
| Rótulos de dados | `#1f2d3d` |
| Grade | `#dbe4ec` |

## 5. One page (`.op-folha`)

| Token | Cor | Uso |
|---|---|---|
| `--op-azul` | `#1A2740` | barras, números grandes, bordas |
| `--op-azul-esc` | `#102840` | títulos |
| `--op-claro` | `#EEF4F8` | fundo do destaque e das linhas de total |
| `--op-medio` | `#C9D6E3` | apoio |
| `--op-pos` | `#1f8a70` | variação positiva |
| `--op-neg` | `#C2560C` | variação negativa |
| fundo da barra | `#DCE6EE` | trilho das barras |
| barra clara | `#176b9c` | segunda barra (tendência) |
| texto | `#334155` / `#64748b` | texto e rótulos secundários |

## 6. Print de 21/10 (barras Parcial e Meta final)

Medida direto de uma imagem; não está no repositório. Use só quando o usuário pedir esse visual.

| Cor | Uso |
|---|---|
| `#0027BD` | barra "Parcial" e faixa lateral |
| `#7C8CD9` | barra "Meta final do mês" |
| `#DDE2F4` | trilho das barras |
| `#EDF0FB` | fundo do bloco |
| `#5A6070` | rótulo da barra |
| `#707684` | valores à direita |

## Bloco CSS pronto (HTML)

```css
:root {
  /* casca do site */
  --navy:#102840; --blue:#176b9c; --cyan:#16a5b8; --ink:#1f2d3d; --muted:#64748b; --line:#dbe4ec; --bg:#f3f6f9;
  /* painel e relatório */
  --preto:#05050D; --marinho:#1A2740; --azul:#394D73; --azul-claro:#49668C; --cinza:#F2F2F2;
  --linha:#dbe4ec; --tint:#e7f0f6; --zebra:#f7fafc; --laranja:#E8710A; --laranja-texto:#C2560C;
  /* estados */
  --neg-fundo:#FFC7CE; --neg-texto:#9C0006;
  --ok-fundo:#dcfce7; --ok-texto:#166534;
  --atencao-fundo:#ffedd5; --atencao-borda:#f59e0b; --atencao-texto:#9a3412;
  --editavel-fundo:#FFF8E1; --editavel-borda:#E0C070;
  --agua-fundo:#e0f2fe; --agua-texto:#075985;
  --esgoto-fundo:#ede9fe; --esgoto-texto:#5b21b6;
  --info-fundo:#e0e7ff; --info-texto:#3730a3;
  /* gráficos */
  --graf-anterior:#A7B5CB; --graf-atual:#1A2740; --graf-alerta:#E8710A;
  /* one page */
  --op-azul:#1A2740; --op-azul-esc:#102840; --op-claro:#EEF4F8; --op-medio:#C9D6E3;
  --op-pos:#1f8a70; --op-neg:#C2560C; --op-trilho:#DCE6EE; --op-barra-clara:#176b9c;
  --op-texto:#334155; --op-texto-2:#64748b;
}
```

## Aplicar fora do HTML

- **Excel (openpyxl):** use o código sem `#` (ex.: `"1A2740"`). Cabeçalho de tabela: fundo `1A2740`, fonte branca; sub-cabeçalho `394D73`; linha de total `e7f0f6` em negrito; zebra `f7fafc`; bordas `dbe4ec`; negativo `FFC7CE` com fonte `9C0006` (ou fonte `C2560C` sem preenchimento).
- **PowerPoint:** fundo branco ou `F2F2F2`; títulos `1A2740`; destaque positivo `1A2740`, negativo `E8710A`; faixa de título com o degradê do relatório (`0b2447 → 14375e → 1b4a76`) e texto branco; gráficos com mês anterior `A7B5CB` e atual `1A2740`.
- **Word:** títulos `1A2740`, subtítulos `394D73`, notas `49668C`; tabelas como no Excel.
- **Gráficos em Python (matplotlib):** anterior `#A7B5CB`, atual `#1A2740`, alerta `#E8710A`, grade `#dbe4ec`, texto `#1f2d3d`.

Fonte que acompanha a paleta: **IBM Plex Sans** (tabelas e números em IBM Plex Sans Condensed), com reserva `'Segoe UI', Arial, sans-serif`.
