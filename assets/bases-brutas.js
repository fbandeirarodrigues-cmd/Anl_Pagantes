/* bases-brutas.js — monta o painel direto das bases de origem, sem a planilha de análise.

   Bases (CSV, como saem do sistema), em qualquer subpasta da pasta conectada:
   - Acompanhamento de arrecadação, um arquivo por mês ("26.10 - Acomp. de Arrecadação.csv"):
     Nº Ligação; Nº Nota; Mês; Ano; ...; Vencimento; ...; Data Crédito; Val. Autenticado; ...; Zona (Localidade);
     Classificação; ...; Cliente; Tipo Fatura; Situação Pagto; ...
   - Fatura de ciclo ("Fatura de ciclo 11-2026.csv"): uma linha por rubrica, com Valor Parcela,
     Data de Vencimento, Referencia de Leitura, Situacao Ligacao, Categoria, bairro, endereço, entrega.
   - SDC (opcional, "SDC_26.12.01_vencido.xlsx" ou .csv): NUM_LIGACAO, Contas_por_cliente, SumVALOR_MULTA,
     SumVALOR_JUROS, Saldo_total.

   Janela: os 3 últimos meses de arrecadação da pasta (ex.: out, nov, dez parcial).
   Detalhe do ciclo (mesma regra de antes) sobre o mês mais antigo da janela B e o ciclo C = B + 1:
   - base = clientes (chave ligação) com pagamento válido no mês B, nas 5 zonas;
   - "pagou no mês" = pagamento válido no mês de C; adiantou = NF mensal paga no mês base com vencimento >= 1º dia de C;
   - fatura C: VL_FAT = soma das parcelas; pago da referência C = pagamentos válidos com Mês/Ano = C (mês de C em diante);
   - situação comparada com HOJE (data do computador), não com uma data fixa.
   Radar (visões por comportamento de pagamento, todos os pagantes da Superintendência Leste na janela):
   - "pagou no mês" = pagamento válido com Data Crédito no mês (qualquer referência);
   - em aberto = fatura de algum ciclo da janela vencida e não paga (pagos da referência em qualquer mês) OU saldo de contas > 0.
   Fatura de ciclo: um ciclo pode vir em vários arquivos (ex.: grupos 401 a 421 e 65); todos são somados.
   Só entram no valor as linhas com Situacao Conta = LIBERADA (a prévia do mês traz contas ainda em leitura/análise).
   Tudo é lido no navegador; nada sai do computador. Depende de bases-excel.js (agregar e leitor de .xlsx). */
(function (global) {
  "use strict";
  const BE = global.BasesExcel, U = BE.util;
  const MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];
  const AB = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"];
  const ZONAS_OK = new Set(U.ZONAS.map((z) => z[0])); // SAO GONCALO, MARICA, ITABORAI, TANGUA, SAQUAREMA
  const VALIDO = new Set(["quitada", "quitada a maior", "quitada a menor"]);
  const norm = (s) => String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9]/g, "");
  const p2 = (n) => String(n).padStart(2, "0");

  /* ---------------- CSV ---------------- */
  async function amostra(arquivo, n) { return new Uint8Array(await arquivo.slice(0, n || 65536).arrayBuffer()); }
  function codificacao(b) {
    if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) return "utf-8";
    try { new TextDecoder("utf-8", { fatal: true }).decode(b.subarray(0, Math.max(0, b.length - 4))); return "utf-8"; }
    catch (e) { return "windows-1252"; }
  }
  function campos(linha, sep) {
    if (linha.charCodeAt(0) !== 34) return linha.split(sep); // sem aspas
    const out = []; let i = 0;
    while (i <= linha.length) {
      if (linha.charCodeAt(i) === 34) {
        let v = "", j = i + 1;
        for (;;) {
          const q = linha.indexOf('"', j);
          if (q < 0) { v += linha.slice(j); i = linha.length + 1; break; }
          if (linha.charCodeAt(q + 1) === 34) { v += linha.slice(j, q + 1); j = q + 2; continue; }
          v += linha.slice(j, q); i = q + 1; break;
        }
        out.push(v);
        const s = linha.indexOf(sep, i); if (s < 0) break; i = s + 1;
      } else {
        const s = linha.indexOf(sep, i);
        if (s < 0) { out.push(linha.slice(i)); break; }
        out.push(linha.slice(i, s)); i = s + 1;
      }
    }
    return out;
  }
  /* Lê o cabeçalho (pula a linha "sep=;") e devolve { enc, sep, cab: [nomes normalizados], linhas: [primeiras linhas] }. */
  async function cabecalho(arquivo) {
    const b = await amostra(arquivo), enc = codificacao(b);
    const t = new TextDecoder(enc).decode(b).replace(/^﻿/, "");
    const L = t.split(/\r?\n/);
    let i = 0, sep = ";";
    const m = /^"?sep=(.)"?$/i.exec(L[0] || ""); if (m) { sep = m[1]; i = 1; }
    else if ((L[0] || "").split(";").length < 3 && (L[0] || "").split(",").length > 3) sep = ",";
    return { enc, sep, pular: i, cab: campos(L[i] || "", sep).map(norm), linhas: L.slice(i + 1, i + 40).filter(Boolean).map((x) => campos(x, sep)) };
  }
  /* Percorre o CSV linha a linha (stream). aoLinha(campos[]). */
  async function lerCsv(arquivo, info, aoLinha, aoBytes) {
    const r = arquivo.stream().pipeThrough(new TextDecoderStream(info.enc)).getReader();
    let buf = "", n = 0, lidos = 0;
    for (;;) {
      const { done, value } = await r.read();
      if (value) { buf += value; lidos += value.length; }
      let i = 0;
      for (;;) {
        const j = buf.indexOf("\n", i);
        if (j < 0) break;
        let ln = buf.slice(i, j); i = j + 1;
        if (ln.endsWith("\r")) ln = ln.slice(0, -1);
        n++;
        if (n <= info.pular + 1 || !ln) continue; // "sep=" e cabeçalho
        aoLinha(campos(ln, info.sep));
      }
      buf = buf.slice(i);
      if (aoBytes) aoBytes(Math.min(lidos, arquivo.size), arquivo.size);
      if (done) { if (buf && n >= info.pular + 1) aoLinha(campos(buf.replace(/\r$/, ""), info.sep)); break; }
    }
  }
  const col = (cab, ...nomes) => { for (const n of nomes) { const i = cab.indexOf(norm(n)); if (i >= 0) return i; } return -1; };
  const num = (s) => { s = String(s || "").trim(); if (!s) return 0; return +(s.indexOf(",") >= 0 ? s.replace(/\./g, "").replace(",", ".") : s) || 0; };
  // datas: "dd/mm/aaaa", "dd/mm/aaaa hh:mm", "aaaa/mm/dd" ou "aaaa-mm-dd" -> "aaaa-mm-dd"
  const data = (s) => {
    s = String(s || "").trim(); let m = /^(\d{2})\/(\d{2})\/(\d{4})/.exec(s); if (m) return m[3] + "-" + m[2] + "-" + m[1];
    m = /^(\d{4})[\/-](\d{2})[\/-](\d{2})/.exec(s); return m ? m[1] + "-" + m[2] + "-" + m[3] : "";
  };
  const zonaCod = (z) => String(z || "").replace(/^\d+\s*-\s*/, "").trim().toUpperCase();

  /* xlsx de saldo vencido: nome começa com "SDC" ou "Saldo de contas" (aceita _ no lugar de espaço), ou está numa pasta "SDC..." */
  function ehSdcXlsx(caminho) {
    const c = String(caminho).replace(/\\/g, "/"), nome = c.split("/").pop();
    return /\.xlsx$/i.test(nome) && !nome.startsWith("~$") && (/^(sdc|saldo[\s_-]*de[\s_-]*contas)/i.test(nome) || /(^|\/)sdc[^/]*\//i.test(c));
  }
  /* ---------------- identificar os arquivos da pasta ---------------- */
  /* base de matrículas (superintendência de cada ligação): nome começando com "Base_Mat" ou pasta com "Matrículas"/"BD_MATR" no nome */
  function ehBdXlsx(caminho) {
    const c = String(caminho).replace(/\\/g, "/"), nome = c.split("/").pop();
    return /\.xlsx$/i.test(nome) && !nome.startsWith("~$") && (/^base[\s_.-]*mat/i.test(nome) || /(^|\/)[^/]*matr[ií]cula[^/]*\//i.test(c) || /(^|\/)bd[\s_-]*matr[^/]*\//i.test(c));
  }
  async function identificar(arquivos) {
    const arr = [], fat = [], sdc = [], bd = [], semCab = [];
    for (const it of arquivos) {
      const nome = it.nome.split("/").pop(), low = nome.toLowerCase();
      if (low.startsWith("~$")) continue;
      // SDC em xlsx: nome começa com "SDC" ou "Saldo de contas", ou o arquivo está numa pasta "SDC..." (ex.: "SDC - Att/Saldo de contas - Vencido.xlsx")
      if (/\.xlsx$/i.test(nome)) { if (ehBdXlsx(it.nome)) bd.push({ it }); else if (ehSdcXlsx(it.nome)) sdc.push({ it, tipo: "xlsx" }); continue; }
      if (!/\.(csv|txt)$/i.test(nome)) continue;
      let h; try { h = await cabecalho(it.arquivo); } catch (e) { continue; }
      const c = h.cab;
      if (c.includes("valautenticado") && c.includes("datacredito")) {
        const iC = c.indexOf("datacredito"), cont = {};
        h.linhas.forEach((l) => { const d = data(l[iC]); if (d) cont[d.slice(0, 7)] = (cont[d.slice(0, 7)] || 0) + 1; });
        let mes = Object.keys(cont).sort((a, b) => cont[b] - cont[a])[0];
        const mn = /(\d{2})\.(\d{2})\s*-/.exec(nome); if (!mes && mn) mes = "20" + mn[1] + "-" + mn[2];
        if (mes) arr.push({ it, h, mes });
      } else if (c.includes("valorparcela") && c.includes("referenciadeleitura")) {
        const iR = c.indexOf("referenciadeleitura"), r0 = h.linhas.map((l) => /^(\d{1,2})\/(\d{4})$/.exec(String(l[iR] || "").trim())).find(Boolean);
        const mn = /(\d{1,2})-(\d{4})/.exec(nome);
        const ciclo = r0 ? r0[2] + "-" + p2(r0[1]) : mn ? mn[2] + "-" + p2(mn[1]) : null;
        if (ciclo) fat.push({ it, h, ciclo });
      } else if (c.includes("numligacao") && c.includes("saldototal")) sdc.push({ it, h, tipo: "csv" });
      else if (/acomp.*arrecada/i.test(nome)) semCab.push({ it, h }); // parte de um arquivo dividido, sem a linha de cabeçalho
    }
    // arrecadação dividida em partes (ex.: "R4 2", "R4 3") que vieram sem cabeçalho: usa o cabeçalho de outro arquivo do mesmo mês
    for (const x of semCab) {
      const nome = x.it.nome.split("/").pop(), mn = /(\d{2})\.(\d{2})\s*-/.exec(nome); if (!mn) continue;
      const mes = "20" + mn[1] + "-" + mn[2], irmao = arr.find((a) => a.mes === mes); if (!irmao) continue;
      arr.push({ it: x.it, mes, semCab: 1, h: { enc: x.h.enc, sep: irmao.h.sep, pular: -1, cab: irmao.h.cab, linhas: [] } });
    }
    // Arrecadação e fatura: o mês/ciclo pode ter vários arquivos (ex.: arrecadação R1 + R4; fatura 401 a 421 + 65), todos somados;
    // o mesmo arquivo (mesmo nome) em duas pastas conta uma vez só, o mais recente.
    const recente = (L, k) => { const m = new Map(); L.forEach((x) => { const o = m.get(k(x)); if (!o || (x.it.modificado || 0) > (o.it.modificado || 0)) m.set(k(x), x); }); return [...m.values()]; };
    const base = (x) => x.it.nome.split("/").pop().toLowerCase();
    return { arr: recente(arr, (x) => x.mes + "|" + base(x)).sort((a, b) => a.mes.localeCompare(b.mes) || base(a).localeCompare(base(b))),
      bd: bd.sort((a, b) => (b.it.modificado || 0) - (a.it.modificado || 0)),
      fat: recente(fat, (x) => x.ciclo + "|" + base(x)).sort((a, b) => a.ciclo.localeCompare(b.ciclo) || base(a).localeCompare(base(b))),
      sdc: sdc.sort((a, b) => (b.it.modificado || 0) - (a.it.modificado || 0)),
      car: global.Carteira ? global.Carteira.identificar(arquivos) : [] }; // Carteira Executiva (carteira.js): o mais recente de cada tipo
  }
  const dia = (d) => d.getFullYear() + "-" + p2(d.getMonth() + 1) + "-" + p2(d.getDate());
  const mesSeg = (ym) => { let [a, m] = ym.split("-").map(Number); m++; if (m > 12) { m = 1; a++; } return a + "-" + p2(m); };
  const mesAnt = (ym) => { let [a, m] = ym.split("-").map(Number); m--; if (!m) { m = 12; a--; } return a + "-" + p2(m); };

  /* ---------------- montar ---------------- */
  /* opcoes: { hoje: Date (padrão: hoje), lerArquivo(item) -> Blob/File } */
  async function montar(arquivos, aoProgresso, opcoes) {
    const prog = aoProgresso || (() => {}), op = opcoes || {};
    const arquivo = async (it) => (op.lerArquivo ? op.lerArquivo(it) : it.arquivo);
    prog("Identificando as bases da pasta...", 0);
    const id = await identificar(arquivos);
    if (!id.fat.length) throw new Error("não encontrei a Fatura de ciclo (.csv) na pasta");
    if (!id.arr.length) throw new Error("não encontrei o Acompanhamento de Arrecadação (.csv) na pasta");
    // janela: até 3 meses seguidos de arrecadação, terminando no mais recente (M)
    // janela escolhida (op.fim = mês atual da janela, "AAAA-MM"): padrão = o mês mais recente da pasta.
    // Janela no passado: só entram os arquivos até o fim dela; posição = último dia do mês atual; sem Saldo de contas (é a foto de hoje).
    const arrTodos = id.arr, TODOS = [...new Set(arrTodos.map((x) => x.mes))].sort();
    const POSS = TODOS.filter((m, i) => i === TODOS.length - 1 || (TODOS.includes(mesAnt(m)) && TODOS.includes(mesAnt(mesAnt(m)))));
    const FIM = POSS.includes(op.fim) ? op.fim : TODOS[TODOS.length - 1], PASSADO = FIM !== TODOS[TODOS.length - 1];
    if (PASSADO) id.arr = id.arr.filter((x) => x.mes <= FIM);
    const W = [id.arr[id.arr.length - 1].mes];
    while (W.length < 3 && id.arr.some((x) => x.mes === mesAnt(W[0]))) W.unshift(mesAnt(W[0]));
    // mês de comparação (B) do detalhe: qualquer mês da janela que tenha a Fatura do ciclo seguinte (C = B + 1). Padrão = o mais antigo.
    const Bs = W.filter((m) => id.fat.some((x) => x.ciclo === mesSeg(m)) && (!PASSADO || mesSeg(m) <= FIM));
    if (!Bs.length) { const C0 = mesSeg(W[0]); throw new Error("falta a Fatura de ciclo " + C0.slice(5) + "-" + C0.slice(0, 4) + " (ciclo seguinte a " + MESES[+W[0].slice(5) - 1] + ", mês mais antigo da arrecadação)"); }
    const B = Bs.includes(op.base) ? op.base : Bs[0], C = mesSeg(B), FC = id.fat.filter((x) => x.ciclo === C);
    const F = FC[0];
    const aBase = id.arr.filter((x) => x.mes === B);
    const aAtu = id.arr.some((x) => x.mes === C), aDep = id.arr.filter((x) => x.mes >= C);
    const aPre = id.arr.filter((x) => W.includes(x.mes) && x.mes < B); // meses da janela antes de B: lidos só para o radar
    // ciclos de fatura usados no radar: do ciclo seguinte ao 1º mês da janela em diante (no máximo 3); não dependem de B
    const REFS = [...new Set(id.fat.map((x) => x.ciclo))].filter((c) => c >= mesSeg(W[0]) && (!PASSADO || c <= FIM)).slice(0, 3);
    const fatArqs = id.fat.filter((x) => REFS.includes(x.ciclo));
    let S = PASSADO ? null : id.sdc[0] || null;
    const BDA = id.bd[0] || null;

 const fimDia = (ym) => { const [a, m] = ym.split("-").map(Number); return new Date(a, m, 0, 12); };
    const hojeD = PASSADO ? fimDia(FIM) : op.hoje || new Date(), hoje = hojeD.getFullYear() + "-" + p2(hojeD.getMonth() + 1) + "-" + p2(hojeD.getDate());
    const mC = +C.slice(5), aC = +C.slice(0, 4), mB = +B.slice(5), aB = +B.slice(0, 4), refC = p2(mC) + "/" + aC, ini = C + "-01";
    const blobs = { pre: await Promise.all(aPre.map((x) => arquivo(x.it))), base: await Promise.all(aBase.map((x) => arquivo(x.it))), bd: BDA ? await Promise.resolve().then(() => arquivo(BDA.it)).catch(() => null) : null, dep: await Promise.all(aDep.map((x) => arquivo(x.it))), fat: await Promise.all(fatArqs.map((x) => arquivo(x.it))), sdc: S ? await Promise.resolve().then(() => arquivo(S.it)).catch(() => null) : null };
    const total = blobs.pre.reduce((a, b) => a + b.size, 0) + blobs.base.reduce((a, b) => a + b.size, 0) + (blobs.bd ? blobs.bd.size : 0) + blobs.dep.reduce((a, b) => a + b.size, 0) + blobs.fat.reduce((a, b) => a + b.size, 0) + (blobs.sdc ? blobs.sdc.size : 0) || 1;
    let feito = 0; const avanca = (t) => (l) => prog(t, Math.min(0.99, (feito + l) / total));

    /* 0) base de matrículas (opcional): superintendência e cidade de cada ligação. Com ela, a Leste é decidida pela ligação
       (vale para clientes da Leste que aparecem na arrecadação de outra regional, ex.: R4); ligação fora da base cai na regra da zona. */
    const bdSup = new Map(); let bdNome = "", bdMotivo = "";
    if (BDA && !blobs.bd) bdMotivo = 'não consegui abrir "' + BDA.it.nome.split("/").pop() + '"';
    else if (BDA) try {
      const ent = await BE.zipEntradas(blobs.bd), abas = await BE.caminhosAbas(blobs.bd, ent), sst = await BE.lerShared(blobs.bd, ent);
      let mp = null; const cache = new Map();
      await BE.lerAba(blobs.bd, ent, sst, Object.values(abas)[0], null, (o) => {
        if (!mp) { const m = {}; Object.entries(o).forEach(([c, v]) => { m[norm(v)] = c; }); if (m.numligacao && m.superintendencia) mp = m; return; }
        let l = o[mp.numligacao]; if (l == null) return; l = typeof l === "number" ? String(Math.round(l)) : String(l).trim();
        const su = String(o[mp.superintendencia] || "").trim().toUpperCase(), ci = mp.cidade ? String(o[mp.cidade] || "").trim() : "";
        const k = su + "|" + ci; let v = cache.get(k); if (!v) { v = { leste: su === "LESTE", ci }; cache.set(k, v); }
        bdSup.set(l, v);
      }, (l, t) => prog("Lendo a base de matrículas...", Math.min(0.99, blobs.bd.size * l / (t || 1) / total)));
      if (!mp) { bdMotivo = '"' + BDA.it.nome.split("/").pop() + '" não tem as colunas NUM_LIGACAO e SUPERINTENDENCIA'; bdSup.clear(); }
      else bdNome = BDA.it.nome.split("/").pop();
      feito += blobs.bd.size;
    } catch (e) { bdMotivo = 'erro ao ler "' + BDA.it.nome.split("/").pop() + '": ' + (e && e.message || e); bdSup.clear(); }
    const daLeste = (l, z) => { const b = bdSup.get(l); return b ? b.leste : ZONAS_OK.has(zonaCod(z)); };
    const zonaDe = (l, z) => { const b = bdSup.get(l); return U.zonaNome(b && b.ci ? b.ci : z); };

    /* radar: todos os pagantes da Leste na janela. Cada pagamento conta só no arquivo do seu mês (evita duplicar). */
    const rd = new Map(); // ligação -> { c, z, cl, tt, pm (bits dos meses de W), pr: { ciclo: pago da referência } }
    const radar = (f, h, mesArq) => {
      const iL2 = h[0], iDc2 = h[1], iVa2 = h[2], iZ2 = h[3], iS2 = h[4], iCli2 = h[5], iMes2 = h[6], iAno2 = h[7], iCl2 = h[8], iN2 = h[9];
      const l = String(f[iL2]).trim();
      if (!daLeste(l, f[iZ2])) return;
      const va = num(f[iVa2]); if (!(va > 0) || !VALIDO.has(String(f[iS2]).trim().toLowerCase())) return;
      const dm = data(f[iDc2]).slice(0, 7); if (dm !== mesArq) return;
      const bit = W.indexOf(dm); if (bit < 0) return;
      const nome = String(f[iCli2]).trim();
      let o = rd.get(l);
      if (!o) { o = { c: nome, z: zonaDe(l, f[iZ2]), cl: iCl2 >= 0 ? String(f[iCl2] || "").trim() : "", tt: false, pm: 0, pr: {}, rp: 0, vm: W.map(() => 0) }; rd.set(l, o); }
      else if (nome && norm(nome) !== norm(o.c)) o.tt = true;
      o.pm |= 1 << bit; o.vm[bit] += va; // valor pago em cada mês (contexto da recuperação)
      const ref = String(f[iAno2]).trim() + "-" + p2(+f[iMes2]);
      if (REFS.includes(ref)) o.pr[ref] = (o.pr[ref] || 0) + va;
      if (bit === W.length - 1 && ref < dm) { // pago no mês mais recente de referências anteriores (pendências)
        o.rp += va;
        const nota = iN2 >= 0 ? String(f[iN2] || "").trim() : ""; // faturas pagas contadas pela nota fiscal (parcelas têm nota 0)
        if (nota && nota !== "0") (o.nfs || (o.nfs = new Set())).add(nota);
      }
    };
    const colsRadar = (h) => [col(h, "Nº Ligação"), col(h, "Data Crédito"), col(h, "Val. Autenticado"), col(h, "Zona (Localidade)"), col(h, "Situação Pagto"), col(h, "Cliente"), col(h, "Mês"), col(h, "Ano"), col(h, "Classificação"), col(h, "Nº Nota")];

    /* 0) meses da janela antes do mês de comparação: só o radar */
    for (let j = 0; j < aPre.length; j++) {
      const a = aPre[j], cr = colsRadar(a.h.cab);
      await lerCsv(blobs.pre[j], a.h, (f) => radar(f, cr, a.mes), avanca("Lendo a arrecadação de " + MESES[+a.mes.slice(5) - 1] + "..."));
      feito += blobs.pre[j].size;
    }
    /* 1) mês base: quem pagou (chave ligação|cliente) */
    const base = new Map(); // ligação -> { l, c, z, nf (maior venc. NF mensal), pa (maior venc. parcela/avulsa), cl }
    for (let j = 0; j < aBase.length; j++) {
    const hA = aBase[j].h.cab, iL = col(hA, "Nº Ligação"), iMes = col(hA, "Mês"), iAno = col(hA, "Ano"), iV = col(hA, "Vencimento"), iDc = col(hA, "Data Crédito"),
      iVa = col(hA, "Val. Autenticado"), iZ = col(hA, "Zona (Localidade)"), iCl = col(hA, "Classificação"), iCli = col(hA, "Cliente"), iT = col(hA, "Tipo Fatura"), iS = col(hA, "Situação Pagto");
    if ([iL, iMes, iAno, iV, iDc, iVa, iZ, iCli, iT, iS].some((i) => i < 0)) throw new Error("o Acompanhamento de Arrecadação não tem as colunas esperadas");
    // Chave = Nº da ligação (matrícula). O nome é só informação: se mudar depois, marca possível troca de titular.
    const crB = colsRadar(hA);
    await lerCsv(blobs.base[j], aBase[j].h, (f) => {
      radar(f, crB, B);
      const l = String(f[iL]).trim();
      if (!daLeste(l, f[iZ])) return;
      if (!VALIDO.has(String(f[iS]).trim().toLowerCase()) || !(num(f[iVa]) > 0)) return;
      if (data(f[iDc]).slice(0, 7) !== B) return;
      const c = String(f[iCli]).trim(), v = data(f[iV]);
      let o = base.get(l);
      if (!o) { o = { l, c, z: zonaDe(l, f[iZ]), nf: "", pa: "", cl: "", tt: false }; base.set(l, o); }
      if (String(f[iT]).toUpperCase().indexOf("NOTA FISCAL MENSAL") >= 0) { if (v > o.nf) o.nf = v; } else if (v > o.pa) o.pa = v;
      if (!o.cl && iCl >= 0) o.cl = String(f[iCl] || "").trim();
    }, avanca("Lendo a arrecadação de " + MESES[mB - 1] + "..."));
    feito += blobs.base[j].size;
    }
    if (!base.size) throw new Error("nenhum pagamento válido em " + MESES[mB - 1] + " nas zonas do painel");

    /* 2) mês da fatura em diante: pagou no mês? pago da referência C */
    const pagouMes = new Set(), pagoRef = new Map(); let corte = "";
    const nomeDif = (o, nome) => { nome = String(nome || "").trim(); if (nome && norm(nome) !== norm(o.c)) o.tt = true; };
    for (let j = 0; j < aDep.length; j++) {
      const a = aDep[j], h = a.h.cab, b = blobs.dep[j];
      const jL = col(h, "Nº Ligação"), jMes = col(h, "Mês"), jAno = col(h, "Ano"), jDc = col(h, "Data Crédito"), jVa = col(h, "Val. Autenticado"), jCli = col(h, "Cliente"), jS = col(h, "Situação Pagto");
      const cr = colsRadar(h);
      await lerCsv(b, a.h, (f) => {
        radar(f, cr, a.mes);
        const k = String(f[jL]).trim(), o = base.get(k); if (!o) return;
        const va = num(f[jVa]); if (!VALIDO.has(String(f[jS]).trim().toLowerCase()) || !(va > 0)) return;
        nomeDif(o, f[jCli]);
        const dc = data(f[jDc]); if (dc > corte && dc <= hoje) corte = dc; // créditos com data futura não mexem na data de corte
        if (a.mes === C && dc.slice(0, 7) === C) pagouMes.add(k);
        if (p2(+f[jMes]) + "/" + String(f[jAno]).trim() === refC) pagoRef.set(k, (pagoRef.get(k) || 0) + va);
      }, avanca("Lendo a arrecadação de " + MESES[+a.mes.slice(5) - 1] + "..."));
      feito += b.size;
    }

    /* 3) faturas dos ciclos C em diante (vários arquivos por ciclo), só das ligações da base e do radar */
    const ligs = new Set([...base.keys(), ...rd.keys()]), fats = new Map(REFS.map((c) => [c, new Map()]));
    let pendentes = 0; // linhas da prévia ainda não liberadas (em leitura/análise)
    for (let j = 0; j < fatArqs.length; j++) {
      const FA = fatArqs[j], hF = FA.h.cab, fat = fats.get(FA.ciclo), fNome = col(hF, "Nome Cliente");
      const fL = col(hF, "N. da Ligacao"), fV = col(hF, "Valor Parcela"), fVe = col(hF, "Data de Vencimento"), fSl = col(hF, "Situacao Ligacao"), fCat = col(hF, "Categoria"),
        fB = col(hF, "Nome do Bairro"), fEnd = col(hF, "Endereco Ligacao"), fE = col(hF, "Situacao Lancamento"), fSc = col(hF, "Situacao Conta");
      if ([fL, fV, fVe].some((i) => i < 0)) throw new Error('a Fatura de ciclo "' + FA.it.nome.split("/").pop() + '" não tem as colunas esperadas');
      await lerCsv(blobs.fat[j], FA.h, (f) => {
        const l = String(f[fL]).trim(); if (!ligs.has(l)) return;
        if (fSc >= 0 && f[fSc] && norm(f[fSc]) !== "liberada") { pendentes++; return; }
        let o = fat.get(l);
        if (!o) {
          o = { s: 0, v: "", sl: f[fSl] || "", k: f[fCat] || "", b: f[fB] || "", a: f[fEnd] || "", e: f[fE] || "" }; fat.set(l, o);
          if (fNome >= 0) { if (FA.ciclo === C && base.has(l)) nomeDif(base.get(l), f[fNome]); const r = rd.get(l); if (r) nomeDif(r, f[fNome]); }
        }
        o.s += num(f[fV]); const v = data(f[fVe]); if (v > o.v) o.v = v;
      }, avanca("Lendo a fatura do ciclo " + FA.ciclo.slice(5) + "/" + FA.ciclo.slice(0, 4) + "..."));
      feito += blobs.fat[j].size;
    }
    const fat = fats.get(C);

    /* 4) SDC (opcional) */
    const sdc = new Map(); let sdcData = "", mapaOk = false, sdcMotivo = "";
    if (S && !blobs.sdc) { sdcMotivo = 'não consegui abrir "' + S.it.nome + '" (veja se o OneDrive já baixou o arquivo e se ele não está aberto no Excel)'; S = null; }
    if (S) try {
      const pega = (o, l) => { const L = String(l).trim(); if (ligs.has(L)) sdc.set(L, o); };
      if (S.tipo === "xlsx") {
        const ent = await BE.zipEntradas(blobs.sdc), abas = await BE.caminhosAbas(blobs.sdc, ent), sst = await BE.lerShared(blobs.sdc, ent);
        const aba = Object.values(abas)[0]; let mapa = null;
        await BE.lerAba(blobs.sdc, ent, sst, aba, null, (o) => {
          if (!mapa) { const m = {}; Object.entries(o).forEach(([c, v]) => { m[norm(v)] = c; }); if (m.numligacao && m.saldototal) { mapa = m; mapaOk = true; } return; }
          if (o[mapa.numligacao] == null) return;
          pega({ sd: U.num(o[mapa.saldototal]), nc: U.num(o[mapa.contasporcliente]), mu: U.num(o[mapa.sumvalormulta]), ju: U.num(o[mapa.sumvalorjuros]) },
            typeof o[mapa.numligacao] === "number" ? Math.round(o[mapa.numligacao]) : o[mapa.numligacao]);
        }, (l, t) => prog("Lendo o SDC...", Math.min(0.99, (feito + blobs.sdc.size * l / (t || 1)) / total)));
      } else {
        mapaOk = true;
        const h = S.h.cab, sL = col(h, "NUM_LIGACAO"), sS = col(h, "Saldo_total"), sN = col(h, "Contas_por_cliente"), sM = col(h, "SumVALOR_MULTA"), sJ = col(h, "SumVALOR_JUROS");
        await lerCsv(blobs.sdc, S.h, (f) => pega({ sd: num(f[sS]), nc: sN >= 0 ? num(f[sN]) : 0, mu: sM >= 0 ? num(f[sM]) : 0, ju: sJ >= 0 ? num(f[sJ]) : 0 }, f[sL]), avanca("Lendo o SDC..."));
      }
      if (!sdc.size && !mapaOk) { sdcMotivo = '"' + S.it.nome + '" não tem as colunas NUM_LIGACAO e Saldo_total'; S = null; }
    } catch (e) { sdcMotivo = 'erro ao ler "' + S.it.nome + '": ' + (e && e.message || e); S = null; sdc.clear(); }
    if (S) {
      const nm = S.it.nome.split("/").pop(), d = /(\d{2})\.(\d{2})\.(\d{2})/.exec(nm);
      sdcData = d ? d[3] + "/" + d[2] + "/20" + d[1] : S.it.modificado ? new Date(S.it.modificado).toLocaleDateString("pt-BR") : "";
    }
    /* 4b) Carteira Executiva (opcional): responsável de cada ligação da base e do radar */
    let EX = {}, carArqs = [], carMotivo = "";
    if (global.Carteira && id.car.length) {
      const c = await global.Carteira.ler(id.car, { lerArquivo: arquivo, aceita: (l) => ligs.has(l), prog });
      EX = c.ex; carArqs = c.arqs; carMotivo = c.motivo;
    }
    prog("Calculando indicadores...", 0.995);

    /* 5) uma linha por cliente, com a situação calculada contra HOJE */
    const dHoje = Date.parse(hoje + "T00:00:00Z"), linhas = [], extra = new Map(), clas = new Map();
    for (const [k, o] of base) {
      const fa = fat.get(o.l), sd0 = sdc.get(o.l), sd = sd0 && sd0.sd > 0 ? U.r2(sd0.sd) : 0;
      const pagou = pagouMes.has(k), adiant = !pagou && ((o.nf && o.nf >= ini) || (!o.nf && o.pa && o.pa >= ini));
      const f = fa ? U.r2(fa.s) : null, p = U.r2(pagoRef.get(k) || 0), y = f === null ? 0 : U.r2(Math.max(0, f - p)), v = fa ? fa.v : "";
      const t = f === null ? 5 : f <= U.TOL ? 4 : y <= U.TOL ? 3 : v < hoje ? 0 : v === hoje ? 1 : 2;
      const d = t === 0 ? Math.round((dHoje - Date.parse(v + "T00:00:00Z")) / 86400000) : 0;
      const ck = !S || t !== 0 ? -1 : sd <= 0 ? 2 : sd < y - U.TOL ? 1 : 0;
      linhas.push({ l: o.l, c: o.c, z: o.z, k: (fa && String(fa.k).trim()) || "SEM CATEGORIA", s: fa ? String(fa.sl).trim().charAt(0) : "",
        f, v, u: pagou ? 1 : adiant ? 2 : 0, t, p, y, d, sd, nc: sd > 0 ? Math.round(sd0.nc) : 0,
        mu: sd0 ? U.r2(sd0.mu) : 0, ju: sd0 ? U.r2(sd0.ju) : 0, x: U.fxIdx(sd), ck, tt: o.tt });
      if (fa) extra.set(o.l, { b: String(fa.b).trim(), a: String(fa.a).trim(), e: String(fa.e).trim() });
      if (o.cl && !clas.has(o.l)) clas.set(o.l, o.cl);
    }
    /* 6) radar: visões por comportamento de pagamento, com débito vencido em aberto */
    const R = radarMontar();
    function radarMontar() {
      const n = W.length; if (n < 2) return null;
      const NM = W.map((m) => MESES[+m.slice(5) - 1]), m1 = n - 2, m2 = n - 1;
      // visões EXCLUSIVAS (v23): cada cliente cai em uma só, pelo padrão de pagamento nos meses da janela (1 = pagou, 0 = não).
      // mt = mês do "não pagou" que é o mês corrente: só entra quem já tem a fatura dessa referência vencida e em aberto
      // (fatura a vencer = em dia). ex = quem tem o padrão mas ficou fora da lista (contado no resumo).
      const AB3 = W.map((m) => MESES[+m.slice(5) - 1].slice(0, 3));
      const V = n === 3 ? [
        { id: "A", nome: "Parou de pagar", pat: [1, 0, 0], prio: 1, desc: "Sem pagamento há 2 meses, com débito vencido", ex: "sem débito vencido (fora do radar)" },
        { id: "B", nome: "Pulou " + NM[1], pat: [1, 0, 1], desc: "Voltou a pagar em " + AB3[2] + ", mas ainda tem débito vencido", ex: "quitaram tudo em " + AB3[2] + " (recuperados)" },
        { id: "C", nome: "Parou em " + NM[2], pat: [1, 1, 0], mt: 2, desc: "Fatura de " + AB3[2] + " vencida e não paga", ex: "sem fatura de " + AB3[2] + " vencida (em dia)" },
        { id: "D", nome: "Pagou só " + NM[1], pat: [0, 1, 0], mt: 2, desc: "Não pagou " + AB3[0] + "; fatura de " + AB3[2] + " vencida e não paga", ex: "sem fatura de " + AB3[2] + " vencida (em dia)" },
        { id: "E", nome: "Pagou os 3 meses", pat: [1, 1, 1], desc: "Paga todo mês, mas acumula débito vencido", ex: "sem débito vencido (em dia)" },
      ] : [
        { id: "C", nome: "Parou em " + NM[m2], pat: [1, 0], mt: 1, desc: "Fatura de " + AB3[m2] + " vencida e não paga", ex: "sem fatura de " + AB3[m2] + " vencida (em dia)" },
        { id: "E", nome: "Pagou os 2 meses", pat: [1, 1], desc: "Paga todo mês, mas acumula débito vencido", ex: "sem débito vencido (em dia)" },
      ];
      const exN = V.map(() => 0);
      const rows = [];
      // recuperação (só com 3 meses): quem pagou em M-2 e não pagou em M-1, e o que fez em M
      const rec = n === 3 ? { n0: 0, pag1: 0, np1: 0, n1: 0, g: [0, 0, 0, 0], v: [0, 0, 0, 0], cat: [{}, {}, {}, {}], lista: [],
        vo0: 0, vp1: 0, vo: [0, 0, 0, 0], vd: [0, 0, 0, 0] } : null; // contexto: R$ pago em M-2 (todos / quem pagou M-1 / por grupo) e R$ pago em M por grupo // g: recuperou, pagou parte, não pagou, sem débito
      for (const [l, o] of rd) {
        const p = W.map((_, i) => !!(o.pm & (1 << i)));
        const coorte = rec && p[0] && !p[1];
        if (rec && p[0]) { rec.n0++; rec.vo0 += o.vm[0]; if (p[1]) { rec.pag1++; rec.vp1 += o.vm[0]; } }
        if (rec && p[1]) rec.np1++;
        const vi = V.findIndex((v) => v.pat.every((x, i) => !!x === p[i]));
        if (!coorte && vi < 0) continue;
        let aberto = 0, k = "";
        const fr = REFS.map((c) => {
          const fa = fats.get(c).get(l); if (fa && !k) k = String(fa.k).trim();
          if (!fa) return [null, "", 0, 5];
          const f = U.r2(fa.s), y = U.r2(Math.max(0, f - (o.pr[c] || 0))), v = fa.v;
          const t = f <= U.TOL ? 4 : y <= U.TOL ? 3 : v < hoje ? 0 : v === hoje ? 1 : 2;
          if (t === 0) aberto += y;
          return [f, v, y, t];
        });
        const s0 = sdc.get(l), sd = s0 && s0.sd > 0 ? U.r2(s0.sd) : 0, deve = aberto > 0 || sd > 0;
        if (coorte) {
          rec.n1++; const gi = p[2] ? (deve ? 1 : 0) : (deve ? 2 : 3); rec.g[gi]++; rec.vo[gi] += o.vm[0]; rec.vd[gi] += o.vm[2];
          rec.v[gi] += gi < 2 ? o.rp : gi === 2 ? Math.max(sd, aberto) : 0;
          { // resumo por categoria de cada grupo (tooltip do Sankey): clientes, contas vencidas e débito vencido
            const ck = k || "SEM CATEGORIA", ct = rec.cat[gi][ck] || (rec.cat[gi][ck] = [0, 0, 0]);
            ct[0]++;
            if (deve) { ct[1] += sd > 0 ? Math.round(s0.nc) : fr.filter((f) => f[3] === 0).length; ct[2] += Math.max(sd, aberto); }
          }
          // lista de quem pagou pendências no mês (recuperou = 0, pagou parte = 1)
          // ra = referências da janela vencidas e em aberto [ciclo, valor]; ou = outras contas vencidas (Saldo de contas além dessas)
          // v27: todos os grupos entram na lista (base completa e popup de "ainda não pagaram"); dv = débito vencido, vo/vd = pago em M-2 e em M
          rec.lista.push({ l, c: o.c, z: o.z, k: k || "SEM CATEGORIA", g: gi, nf: o.nfs ? o.nfs.size : 0, v: gi < 2 ? U.r2(o.rp) : 0, sd, tt: o.tt ? 1 : 0,
            dv: U.r2(Math.max(sd, aberto)), vo: U.r2(o.vm[0]), vd: U.r2(o.vm[2]),
            ra: REFS.map((c, j) => [c.slice(5) + "/" + c.slice(2, 4), fr[j][2], fr[j][3]]).filter((x) => x[2] === 0).map((x) => [x[0], x[1]]),
            ou: U.r2(Math.max(0, sd - aberto)), nc: sd > 0 ? Math.round(s0.nc) : 0 });
        }
        if (vi < 0) continue;
        const v = V[vi];
        let entra = deve;
        if (v.mt != null) { // não pagou o mês corrente: só conta se a fatura dessa referência já venceu e está em aberto
          const j = REFS.indexOf(W[v.mt]);
          if (j >= 0) entra = fr[j][3] === 0;
        }
        if (!entra) { exN[vi]++; continue; } // fora da lista: sem débito / fatura a vencer / recuperado
        rows.push({ l, c: o.c, z: o.z, k: k || "SEM CATEGORIA", cl: o.cl, tt: o.tt ? 1 : 0, pm: o.pm, fr, sd, nc: sd > 0 ? Math.round(s0.nc) : 0,
          ft: U.r2(fr.reduce((a, f) => a + (f[0] || 0), 0)),
          dv: U.r2(Math.max(sd, aberto)), b: 1 << vi });
      }
      rows.sort((a, b) => b.dv - a.dv);
      return { meses: W, nomes: NM, refs: REFS.map((c) => c.slice(5) + "/" + c.slice(2, 4)), views: V.map((v, i) => ({ id: v.id, nome: v.nome, prio: v.prio || 0, pat: v.pat, desc: v.desc, ex: v.ex, exN: exN[i] })),
        temSdc: !!S, pendentes, rows, rec: rec && { ...rec, v: rec.v.map(U.r2), vo0: U.r2(rec.vo0), vp1: U.r2(rec.vp1), vo: rec.vo.map(U.r2), vd: rec.vd.map(U.r2) } };
    }

    const br = (iso) => iso ? iso.slice(8, 10) + "/" + iso.slice(5, 7) + "/" + iso.slice(0, 4) : "";
    const fimBase = new Date(Date.UTC(aB, mB, 0)).getUTCDate();
    const per = {
      ciclo: p2(mC) + "/" + String(aC).slice(2), cicloArq: p2(mC) + "-" + String(aC).slice(2), mesBase: MESES[mB - 1], mesAtual: MESES[mC - 1], abBase: AB[mB - 1], abAtual: AB[mC - 1],
      baseIni: "01/" + p2(mB), baseFim: p2(fimBase) + "/" + p2(mB) + "/" + aB, adiant: "01/" + p2(mC) + "/" + aC,
      corte: corte ? br(corte).slice(0, 5) : "", corteAno: br(corte),
      diaPos: corte ? br(new Date(Date.parse(corte + "T00:00:00Z") + 86400000).toISOString().slice(0, 10)).slice(0, 5) : "",
      sdcData: S ? sdcData : "", sdcDia: S ? sdcData.slice(0, 5) : "",
      fontes: [...aPre.map((a) => a.it.nome), ...aBase.map((a) => a.it.nome), ...aDep.map((a) => a.it.nome), ...fatArqs.map((x) => x.it.nome)].concat(S ? [S.it.nome] : []).map((n) => n.split("/").pop()).concat(carArqs),
      semMesAtual: !aAtu, sdcMotivo: PASSADO ? "janela passada: o Saldo de contas é a foto de hoje" : sdcMotivo, bd: bdNome,
      todos: TODOS, possiveis: POSS, fim: FIM, passado: PASSADO, bdMotivo, car: carArqs, carMotivo,
      bdMod: BDA && BDA.it.modificado ? dia(new Date(BDA.it.modificado)) : "", carArqs: global.Carteira ? global.Carteira.resumoArqs(id.car) : [],
      // meses que podem ser escolhidos como comparação no detalhe (B → fatura B + 1)
      base: B, bases: Bs.map((m) => { const c = mesSeg(m); return { mes: m, nome: MESES[+m.slice(5) - 1], ab: AB[+m.slice(5) - 1], ciclo: c.slice(5) + "/" + c.slice(2, 4), abC: AB[+c.slice(5) - 1] }; }),
      // datas dos arquivos (modificação), para o aviso "bases atualizadas hoje?"; diario = precisa ser de hoje
      // 3 bases do dia: arrecadação do mês, faturamento (prévia) do ciclo mais recente e saldo de contas
      arqs: (() => {
        const md = (it) => (it.modificado ? dia(new Date(it.modificado)) : "");
        const mU = arrTodos[arrTodos.length - 1].mes, aU = arrTodos.filter((x) => x.mes === mU), aM = { mes: mU, it: aU.map((x) => x.it).sort((a, b) => (a.modificado || 0) - (b.modificado || 0))[0] }, cU = id.fat[id.fat.length - 1].ciclo, fU = id.fat.filter((x) => x.ciclo === cU);
        const fMin = fU.map((x) => ({ n: x.it.nome.split("/").pop(), m: md(x.it) })).sort((a, b) => (a.m || "").localeCompare(b.m || ""));
        return [
          { tipo: "arr", rot: "Arrecadação " + AB[+aM.mes.slice(5) - 1], mes: aM.mes, nome: aU.map((x) => x.it.nome.split("/").pop()).join(", "), mod: md(aM.it), diario: 1 },
          { tipo: "fat", rot: "Faturamento " + cU.slice(5) + "/" + cU.slice(2, 4), mes: cU, nome: fMin.map((x) => x.n).join(", "), mod: fMin[0].m, diario: 1 },
          { tipo: "sdc", rot: "Saldo de contas", nome: S ? S.it.nome.split("/").pop() : "", mod: S ? md(S.it) : "", diario: 1 },
        ];
      })(),
    };
    const r = BE.agregar(linhas, { extra, clas, hoje: br(hoje), per, temSdc: !!S });
    r.R = R; r.EX = EX;
    prog("Pronto.", 1);
    return r;
  }

  /* chave de cache: arquivos usados + data de hoje (a situação muda de um dia para o outro).
     O sufixo "bbN" é a versão do formato dos dados calculados: SUBIR sempre que montar() passar a devolver algo novo (ex.: rec.cat),
     senão o navegador reaproveita o resultado antigo e a melhoria não aparece. */
  async function assinatura(arquivos, hoje) {
    const id = await identificar(arquivos), it = [...id.arr, ...id.fat, ...id.sdc.slice(0, 1), ...id.bd.slice(0, 1), ...id.car].map((x) => x.it);
    if (!id.fat.length) return null;
    const h = hoje || new Date();
    return [h.getFullYear(), h.getMonth() + 1, h.getDate(), "bb19"].concat(it.map((i) => [i.nome, i.tamanho, i.modificado && +new Date(i.modificado)].join(":"))).join("|");
  }

  global.BasesBrutas = { montar, identificar, assinatura, ehSdcXlsx, ehBdXlsx };
})(typeof window !== "undefined" ? window : globalThis);
