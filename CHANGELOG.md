# Versões
- v1 – Comparativo Out × Nov (Excel com 2 abas originais + análise com coluna conclusiva e motivos).
- v2 – Fatura 11/26 (valor e vencimento), status vs hoje, Dashboard e Lista de Cobrança (Excel) + painel HTML azul/branco.
- v3 – Painel: Top 10 por faturamento com filtro de prioridade e exportação; lista dos que pagaram em out, não em nov, vencidos;
  parâmetros ao final.
- v4 – Categoria (col. AD) em vez de situação da ligação; barras lado a lado; filtro de classificação; filtros multi-seleção com busca;
  HTML independente.
- v5 – SDC: saldo total vencido de todas as contas, cluster por faixa, conferência SDC × 11/26, filtro de faixa, lista por situação da fatura
  com exportação, Excel com novas colunas/aba Base SDC e correção dos indicadores do Dashboard.
- v6 – Layout: grade 2×2, KPIs em 5 cards (contas+saldo unificados, nota SDC), acordeões.
- v7 – Migração para GitHub (repositório público): painel sem dados embutidos, botão "📁 Conectar pasta" que lê
  `resumo.json`/`data.json`/`sdc.json` (ou o HTML independente) da pasta local/OneDrive e lembra a pasta;
  paleta Águas do Rio (skill cores-aguas) e IBM Plex Sans; exportação Excel local (xlsx_mini) sem depender do claude.ai.
- v8 – Painel lê direto o Excel `Acompanhamento_Cobranca_Out_x_Nov_2026_com_SDC.xlsx` da pasta conectada
  (leitor de .xlsx em stream no navegador, barra de progresso, cache no navegador); números conferidos com o v6 (0 diferenças).
- v9 – Botão "⬇ Baixar HTML independente": arquivo único com os dados atuais, abre offline sem acesso à pasta,
  com filtros, busca e exportação em Excel.
- v10 – Painel lê as bases brutas da pasta HOST_BASES (`assets/bases-brutas.js`): CSVs mensais de arrecadação,
  "Fatura de ciclo MM-AAAA" e SDC (opcional). Ciclo = fatura mais recente; base = pagantes do mês anterior na
  Superintendência Leste; situação calculada contra a data de hoje; chave só por ligação, com aviso de possível troca
  de titular; botão "🔄 Atualizar"; períodos e textos dinâmicos; sem SDC as seções de SDC ficam ocultas.
- v11 – Saldo de contas atualizado diariamente (pasta "SDC - Att", arquivo "Saldo de contas - Vencido.xlsx") e
  aviso no topo: verde com as bases do dia, laranja piscando pedindo atualização quando estão desatualizadas.
- v12 – Radar com 4 visões em sanfona (pagou em M-2 e não em M-1 nem M; pagou em M-2 e não em M-1; pagou em M-2 e M-1 e
  não em M; pagou em M-1 e não em M), sobre os 3 últimos meses de arrecadação, só com quem tem débito vencido em aberto
  (fatura vencida não paga ou saldo de contas); prévia de faturamento consolidada (vários arquivos por ciclo, só LIBERADA);
  aviso compacto com as 3 bases do dia (arrecadação, faturamento, saldo de contas); exportação Excel por visão.
- v13 – Sanfonas do radar mostram o Top 10 por faturamento (faturas da janela somadas; exportação traz a lista completa);
  card "Recuperação" com fluxo (Sankey) de quem pagou em M-2 e não pagou em M-1: recuperou, pagou parte, ainda não pagou,
  sem débito vencido, com quantidade e valor recuperado (pagamentos em M de referências anteriores).
- v14 – Popup dos recuperados (clique nos cards de recuperação): Top 10 por valor recuperado, seletor Recuperaram /
  Pagaram parte / Todos e download da base (matrícula, nome, cidade, categoria, faturas pagas por NF, valor recuperado,
  saldo de contas). Data "pagamentos até" não passa de hoje (o arquivo traz créditos com data futura).
- v15 – Cards no padrão Quantidade | R$, % e detalhe da análise (radar e recuperação); card "Pagaram parte"
  (quitação parcial) no lugar de "Valor recuperado" e total recuperado embaixo; popup e Excel mostram o que falta pagar
  (referências da janela vencidas em aberto + outras contas do Saldo de contas) e marcam CONFERIR BAIXA quando o saldo
  é igual ao valor pago.
- v16 – Popup dos recuperados: "Faturas em aberto" mostra só as faturas da base de faturamento (vencidas e não pagas);
  o restante fica no saldo e na nova coluna "Contas vencidas" (Contas_por_cliente do Saldo de contas). CONFERIR BAIXA
  junto do saldo.
- v17 – Filtro de categoria em todas as sanfonas do radar (com a contagem de clientes por categoria); vale para o Top 10 e a exportação.
- v18 – Sankey da recuperação: "Sem débito vencido" no topo e em azul-marinho; tooltip ao passar o mouse nas barras e fluxos com o resumo por categoria (clientes | contas vencidas | débito vencido). Resumo calculado em `bases-brutas.js` (`rec.cat`), sem dados no HTML.
- v19 – Sankey: "Sem débito vencido" em Azul Mar `#0027BD`. Novo padrão institucional (skill `padrao-aegea`: paleta, regras, submarcas, grafismos) e os 10 ícones Aegea em `assets/padrao-aegea/icones/`.
- v20 – Painel inteiro no padrão institucional: Azul Mar `#0027BD` (principal), Azul Mar – Sombra `#111799` (cabeçalho/botões), Turquesa Rio `#17E3CB` (ativo), Laranja-da-Baía `#FE952B` (alerta), neutros Cinza 1/3/4; Excel exportado com cabeçalho Azul Mar. Verde de "Recuperaram" e laranja escuro de texto (`#C2560C`) mantidos por legibilidade.
- v21 – Corrige o tooltip do Sankey que não aparecia online: o cache do navegador guardava o cálculo antigo (sem `rec.cat`). Versão do cache `bb8` → `bb9`; regra registrada no CLAUDE.md.
- v22 – Sanfonas: botão de abrir/fechar em círculo com seta e tooltip ("Clique para abrir" / "Clique para fechar") em todas;
  no radar, o resumo por zona aparece com a sanfona fechada, o "Exportar em Excel" sobe para a linha do título e
  busca/zona/categoria só aparecem ao abrir.
- v23 – Radar com visões exclusivas (cada cliente em uma só): 1 Parou de pagar (PRIORIDADE vermelha piscando), 2 Pulou nov,
  3 Parou em dez, 4 Pagou só nov e a nova 5 Pagou os 3 meses (paga, mas acumula débito vencido). Nas visões 3 e 4 só entra
  quem já tem a fatura de dez vencida (a vencer = em dia). Títulos curtos com chips dos meses pagos/não pagos; resumo de quem
  tem o padrão mas ficou fora da lista. Cache `bb9` → `bb10`, scripts `?v=24`.
- v24 – Painel em abas (Radar de fuga · Recuperação · Detalhe da fatura · Regras), com faixa de abertura numerada em cada
  análise para marcar a troca de assunto; a aba escolhida fica lembrada. Detalhe da fatura com **mês de comparação**
  selecionável (ex.: out × nov / fatura 11/26 ou nov × dez / fatura 12/26), recalculado na hora e guardado em cache por mês;
  o radar não muda com o mês escolhido. Sanfonas do detalhe no padrão do radar (título curto, resumo, Excel na linha do título,
  seta com tooltip); "Vencidos por categoria" virou sanfona. Cache `bb10` → `bb11`, scripts `?v=25`.
- v25 – Volta o tooltip por categoria do Sankey (o resumo `rec.cat` tinha sido apagado sem querer na reescrita das visões da v23).
  Cache `bb11` → `bb12`, scripts `?v=26`.
- v26 – Recuperação com contexto do todo: barras 100% de clientes e de R$ arrecadado no mês de partida (pagaram nos 2 meses ×
  os 4 grupos de quem não pagou em M-1), legenda com quantidade, R$ e % de cada grupo, e a frase-resumo (quanto quem parou
  pagava e quanto já voltou em pendências). Leitor guarda o valor pago por mês (`rec.vo0`, `vp1`, `vo`, `vd`). Cache `bb13`, `?v=27`.
- v27 – Recuperação: botão "Baixar base completa" acima do Sankey (todos os clientes que pagaram em M-2 e não pagaram em M-1,
  com a situação em M, pago em M-2 e em M, valor recuperado, débito vencido, faturas em aberto e saldo de contas); novo cartão
  "Ainda não pagaram" com popup (Top 10 por débito vencido) e download do grupo; popup na cor do grupo (as mesmas do Sankey).
  `rec.lista` passa a ter os 4 grupos (+ `dv`, `vo`, `vd`). Cache `bb14`, scripts `?v=28`.
- v28 – Recuperação: tirado o botão "Baixar base completa"; tooltips nos cartões (Recuperados, Pagaram parte, Ainda não pagaram) explicando que o clique abre a lista e permite baixar em Excel; link dos cartões padronizado ("Ver clientes e baixar em Excel ›"). Scripts em ?v=29.
- v29 – Arrecadação: o mês pode ter vários arquivos (ex.: R1 + R4), todos somados (antes ficava só o mais recente e a recuperação zerava). Nova base opcional de matrículas (pasta BD_MATRICULAS): define a Superintendência de cada ligação e a cidade exibida; inclui clientes da Leste que pagam pela arrecadação de outra regional. Cache bb15, scripts ?v=30.
- v30 – Recuperação: as barras "O todo" mostram o % de cada status sobre o total (partes estreitas com o rótulo acima da barra, em duas alturas; no celular só os que cabem). Rodapé sem mudança. Scripts ?v=31.
- v31 – Menu lateral com ícones (skill menu-lateral) no lugar das abas horizontais: grupos Fuga de débitos (Radar, Recuperação), Faturamento (Detalhe da fatura) e Consulta (Regras); no celular continua a barra no topo; some na impressão. Scripts ?v=32.
- v32 – Pastas livres: as bases são achadas pelo nome do arquivo ou pelo cabeçalho em qualquer subpasta da HOST_BASES (pode organizar as pastas por tipo). Base de matrículas também é reconhecida numa pasta com "Matrículas" no nome; aviso do saldo de contas sem citar a pasta "SDC - Att". Scripts ?v=33.
- v33 – Padrão do Guia de Marca Aegea (skill `marca-aegea`): logo Águas do Rio em vetor no topo do menu lateral e cabeçalho com a textura "Lençóis" (embutida no CSS); botões e status do cabeçalho com fundo azul translúcido para manter a leitura. Scripts ?v=34.
- v34 – Carteira Executiva (mesma base e regra do One Page do DRE_ARREC v3.24): arquivos "GC Privado…", "Judicial…" e "Pública…" da pasta `HOST_BASES\Carteira Executiva` (vale o mais recente de cada tipo), cruzados pela matrícula. O responsável aparece abaixo do nome do cliente (👤) no Radar, na Recuperação e no Detalhe da fatura; sem executivo ou faturão, fica em branco. A busca também procura pelo nome do executivo e os Excel ganham as colunas "Executivo de contas (GC Privado)", "Analista judicial" e "Faturão (Pública)". Também no HTML independente.
- v35 – Faturão da Pública abreviado na linha do cliente ("Faturão 99 · Sec. Educação SG", cidades com sigla: SG, ITA, MAR, TAN, SAQ, RJ), igual ao DRE_ARREC v3.24.1. O nome completo fica na dica ao passar o mouse, na busca e no Excel.
- v36 – Barra de atualização no padrão do DRE_ARREC e do Anl_Condominos: linha resumida (título + bolinha por base) que abre o detalhe de cada base em "▾ detalhes", com a dica de cada arquivo. Itens: Acomp. de Arrecadação, Faturamento e Saldo de contas (diárias), Base de matrículas e Carteira Executiva (mensais). Não aparece no HTML independente.
- v37 – Barra de atualização sem o texto "Atualizar: …": ficam só as bolinhas por base e o "▾ detalhes" (o resumo vai para a dica do mouse).
- v38 – Identidade de cor da Superintendência Leste, igual ao DRE_ARREC v3.31: fundo azul claro (Azul Mar clareado, `#E8ECFA`) e faixa Azul Mar embaixo do cabeçalho. Impressão continua em fundo branco.
- v39 – Faturões estaduais (Bloco 1 da Pública) com a sigla do órgão em vez do nome longo: 52 · SEEDUC UE, 57 · PMERJ, 66 · SEAP, 69 · TJRJ, 92 · CBMERJ etc. Os faturões municipais continuam como estavam.
- v40 – Ícone da aba do navegador com o símbolo da Águas do Rio (`assets/img/favicon.svg`) no lugar do globo, igual ao DRE_ARREC 3.34.3.
- v41 – Radar de fuga como no painel de condomínios: os cards das visões viram seletores (o card clicado fica destacado, com "Lista abaixo ↓") e mostram uma lista só, com o Top 10 daquela visão, no lugar das 5 sanfonas. Busca, zona, categoria e Excel continuam por visão (os filtros ficam guardados ao trocar de card) e o painel lembra a última visão escolhida.
- v42 – Página mais larga (até 1640 px, antes 1180 px) e lista do radar sem rolagem lateral: as colunas se ajustam e os detalhes das faturas quebram linha. Valor dos cards do radar com fonte que se ajusta à largura, para não cortar (ex.: "R$ 10,82 mi").
- v43 – Arrecadação dividida em partes (ex.: "26.12 - … R1", "R4 1", "R4 2", "R4 3"): todas somadas, como antes; agora também quando uma parte vem sem a linha de cabeçalho (usa o cabeçalho de outro arquivo do mesmo mês, pelo "AA.MM" do nome). Scripts ?v=38.
- v44 – Escolha dos meses comparados (igual ao painel de condomínios): botão 📅 "out → nov → dez /26" no cabeçalho abre o popup com os meses da pasta; clicar no mês atual traz os 2 anteriores. Padrão = mês mais recente (a análise anda sozinha quando o arquivo do mês novo chega); janela passada = só arquivos até o fim dela, posição no último dia do mês, sem Saldo de contas. `montar(..., {fim})`, `per.todos/possiveis/fim/passado`, localStorage `anl_fim`, cache bb19 por janela. Scripts ?v=39.
- v45 – Popup da Recuperação com filtros de cidade e categoria (com a quantidade de clientes do grupo; valem ao trocar de grupo, no Top 10 e no Excel, e o nome do arquivo indica o filtro). Matrícula clicável para copiar ("Copiada ✓") no popup, na lista do radar e no detalhe da fatura.
