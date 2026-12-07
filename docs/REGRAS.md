# Regras de negócio

- Ciclo C = fatura de ciclo mais recente na pasta; mês base B = C − 1 (ex.: ciclo 11/26 → base outubro/26).
- Base: clientes da Superintendência Leste (5 zonas) com pagamento válido no mês B (Data Crédito em B),
  Val. Autenticado > 0. Pagamento válido: Quitada, Quitada a maior/menor; excluídos duplicado, duplicidade,
  conta cancelada, estornado. Novos pagantes entram sozinhos a cada mês.
- Chave: **ligação**. O nome do cliente não é chave (pode haver troca de titularidade): quando o nome muda entre
  base, pagamentos do mês C ou fatura, a linha recebe o aviso "TROCA DE TITULAR?".
- Data de corte ("hoje"): sempre a data do dia em que o painel é aberto.
- Fatura 11/26 (planilha Fatura de ciclo 11-2026): VL_FAT e data de vencimento.
- Saldo 11/26 = max(0, VL_FAT − pago da referência 11/26 até 30/11). Tolerância R$ 0,50.
- Situação da fatura vs hoje (data do dia): SEM FATURA 11/26; FATURA ZERADA (VL_FAT ≤ 0,50); QUITADA (saldo ≤ 0,50);
  VENCIDA (venc < hoje); VENCE HOJE; A VENCER.
- Prioridade 1-ALTA: VENCIDA e "Pagou em out e NÃO pagou em nov". 2-MÉDIA: demais VENCIDAS.
  Quem adiantou referência (pagou em B nota com vencimento ≥ 1º dia de C) está em dia.
- Grande cliente: saldo vencido ≥ R$ 5.000.
- Faixa de atraso: 1–7, 8–15, 16–30, >30 dias.
- SDC (saldo de contas vencido, "Saldo de contas - Vencido.xlsx" do dia; antes SDC_26.12.01_vencido.xlsx): "Saldo_total" por ligação usado como veio (multa e juros só informativos);
  ligação ausente = sem saldo. O SDC trata como vencidas as faturas com vencimento até 01/12.
- Cluster de saldo vencido (limite superior incluído): 0 sem saldo; ≤100; ≤500; ≤1.000; ≤5.000; ≤20.000; >20.000.
- Conferência SDC × 11/26 (só VENCIDA): sem saldo no SDC → "Sem saldo no SDC (conferir pagamento em 01/12)";
  SDC < saldo 11/26 − tolerância → "SDC menor que o saldo 11/26 (conferir)"; senão "Compatível".

## Radar (v12)
- Janela: os 3 últimos meses seguidos de arrecadação na pasta (M-2, M-1, M; M pode ser parcial). O detalhe do ciclo usa
  B = mês de comparação e C = B + 1. B pode ser qualquer mês da janela que tenha a Fatura de ciclo seguinte (seletor na aba
  Detalhe; padrão = o mais antigo, ex.: outubro × fatura 11/26). O radar e a recuperação não mudam com B.
- Pagou no mês = pagamento válido, na Superintendência Leste, com Data Crédito no mês (qualquer referência). Cada pagamento
  conta só no arquivo do seu mês.
- Em aberto = fatura de algum ciclo ≥ C vencida (vencimento < hoje) com saldo > R$ 0,50 (valor − pago da referência em
  qualquer mês) OU Saldo de contas > 0. Sem débito vencido, o cliente sai do radar.
- Visões EXCLUSIVAS (v23): cada cliente cai em uma só, pelo padrão de pagamento nos 3 meses (✔ pagou, ✘ não):
  1 **Parou de pagar** ✔✘✘ (prioridade) · 2 **Pulou M-1** ✔✘✔ · 3 **Parou em M** ✔✔✘ · 4 **Pagou só M-1** ✘✔✘ ·
  5 **Pagou os 3 meses** ✔✔✔. Todas exigem débito vencido. Nas visões 3 e 4 (não pagou o mês atual) só entra quem já tem a
  fatura da referência de M vencida e em aberto: fatura a vencer = em dia. Quem tem o padrão e fica fora da lista é contado
  no resumo da sanfona (sem débito / recuperados / sem fatura de M vencida). Pagou em M as referências anteriores e zerou o
  débito = sai do radar (é o "recuperou" do Sankey). Visão 1 = "ainda não pagou" e visão 2 = "pagou parte" do Sankey.
  Padrões ✘✘✘, ✘✔✔ e ✘✘✔ não entram. Com só 2 meses: Parou em M (✔✘) e Pagou os 2 meses (✔✔).
- Débito vencido = maior entre Saldo de contas e soma das faturas vencidas em aberto. Grande = a partir de R$ 5.000.
- Prévia de faturamento: arquivos do mesmo ciclo são somados; só linhas com Situacao Conta = LIBERADA.
- Sanfonas: Top 10 por faturamento = soma das faturas da janela (ex.: 11/26 + 12/26); o Excel exporta a lista completa.
- Recuperação (com 3 meses): coorte = pagou em M-2 e não pagou em M-1. Em M: **recuperou** = pagou em M e está sem débito
  vencido; **pagou parte** = pagou em M e ainda tem débito; **ainda não pagou** = sem pagamento em M e com débito (= visão A);
  **sem débito vencido** = não pagou, mas não tem conta vencida. Valor recuperado = pagamentos em M de referências
  anteriores a M (pendências). É uma foto do dia: não guarda histórico.
- Contexto da recuperação: total de quem pagou em M-2 (clientes e R$ pago em M-2, só pagamentos válidos da Leste com Data
  Crédito em M-2), dividido em "pagaram em M-1" e os 4 grupos da coorte. "Já voltaram" = valor recuperado (recuperaram + pagaram
  parte) comparado com o que a coorte pagava em M-2.
- Popup dos recuperados: faturas pagas = notas fiscais distintas (Nº Nota ≠ 0: NF mensal e avulsa) de referências
  anteriores pagas no mês; parcelas (nota 0) entram no valor recuperado, mas não na contagem.
- Data de corte ("pagamentos até"): maior Data Crédito até hoje; créditos com data futura contam como pagos, mas não movem a data.
- Faturas em aberto (popup): só as faturas da base de faturamento (ciclos da janela) vencidas e não pagas, com o valor em
  aberto. O que não está na base aparece no saldo de contas vencido e em "Contas vencidas" (Contas_por_cliente do Saldo de contas). CONFERIR BAIXA = saldo de contas
  igual ao valor pago no mês (±R$ 1): provável pagamento ainda sem baixa no Saldo de contas.
- Cards: Quantidade | R$; % (radar: sobre quem pagou no mês de partida da visão; recuperação: sobre quem não pagou em M-1);
  detalhe do que a análise mostra.
