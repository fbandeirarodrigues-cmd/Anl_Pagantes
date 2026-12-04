/* bases-brutas.js — monta o painel direto das bases de origem, sem a planilha de análise.

   Bases (CSV, como saem do sistema), em qualquer subpasta da pasta conectada:
   - Acompanhamento de arrecadação, um arquivo por mês ("26.10 - Acomp. de Arrecadação.csv"):
     Nº Ligação; Nº Nota; Mês; Ano; ...; Vencimento; ...; Data Crédito; Val. Autenticado; ...; Zona (Localidade);
     Classificação; ...; Cliente; Tipo Fatura; Situação Pagto; ...
   - Fatura de ciclo ("Fatura de ciclo 11-2026.csv"): uma linha por rubrica, com Valor Parcela,
     Data de Vencimento, Referencia de Leitura, Situacao Ligacao, Categoria, bairro, endereço, entrega.
   - SDC (opcional, "SDC_26.12.01_vencido.xlsx" ou .csv): NUM_LIGACAO, Contas_por_cliente, SumVALOR_MULTA,
     SumVALOR_JUROS, Saldo_total.

   Regra (docs/REGRAS.md), sempre sobre o ciclo de fatura mais recente C:
   - base = clientes (chave ligação + nome) com pagamento válido no mês anterior a C, nas 5 zonas;
   - "pagou no mês" = pagamento válido no mês de C; adiantou = NF mensal paga no mês base com vencimento >= 1º dia de C;
   - fatura C: VL_FAT = soma das parcelas; pago da referência C = pagamentos válidos com Mês/Ano = C (mês de C em diante);
   - situação comparada com HOJE (data do computador), não com uma data fixa.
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
  async function identificar(arquivos) {
    const arr = [], fat = [], sdc = [];
    for (const it of arquivos) {
      const nome = it.nome.split("/").pop(), low = nome.toLowerCase();
      if (low.startsWith("~$")) continue;
      // SDC em xlsx: nome começa com "SDC" ou "Saldo de contas", ou o arquivo está numa pasta "SDC..." (ex.: "SDC - Att/Saldo de contas - Vencido.xlsx")
      if (/\.xlsx$/i.test(nome)) { if (ehSdcXlsx(it.nome)) sdc.push({ it, tipo: "xlsx" }); continue; }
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
    }
    // mesmo mês/ciclo em mais de uma pasta: fica o arquivo mais recente
    const recente = (L, k) => { const m = new Map(); L.forEach((x) => { const o = m.get(x[k]); if (!o || (x.it.modificado || 0) > (o.it.modificado || 0)) m.set(x[k], x); }); return [...m.values()]; };
    return { arr: recente(arr, "mes").sort((a, b) => a.mes.localeCompare(b.mes)), fat: recente(fat, "ciclo").sort((a, b) => a.ciclo.localeCompare(b.ciclo)),
      sdc: sdc.sort((a, b) => (b.it.modificado || 0) - (a.it.modificado || 0)) };
  }
  const dia = (d) => d.getFullYear() + "-" + p2(d.getMonth() + 1) + "-" + p2(d.getDate());
  const mesAnt = (ym) => { let [a, m] = ym.split("-").map(Number); m--; if (!m) { m = 12; a--; } return a + "-" + p2(m); };

  /* ---------------- montar ---------------- */
  /* opcoes: { hoje: Date (padrão: hoje), lerArquivo(item) -> Blob/File } */
  async function montar(arquivos, aoProgresso, opcoes) {
    const prog = aoProgresso || (() => {}), op = opcoes || {};
    const arquivo = async (it) => (op.lerArquivo ? op.lerArquivo(it) : it.arquivo);
    prog("Identificando as bases da pasta...", 0);
    const id = await identificar(arquivos);
    if (!id.fat.length) throw new Error("não encontrei a Fatura de ciclo (.csv) na pasta");
    const F = id.fat[id.fat.length - 1], C = F.ciclo, B = mesAnt(C);
    const aBase = id.arr.find((x) => x.mes === B);
    if (!aBase) throw new Error("falta o Acompanhamento de Arrecadação de " + MESES[+B.slice(5) - 1] + "/" + B.slice(0, 4) + " (mês anterior à fatura " + C.slice(5) + "/" + C.slice(0, 4) + ")");
    const aAtu = id.arr.find((x) => x.mes === C), aDep = id.arr.filter((x) => x.mes >= C);
    let S = id.sdc[0] || null;

    const hojeD = op.hoje || new Date(), hoje = hojeD.getFullYear() + "-" + p2(hojeD.getMonth() + 1) + "-" + p2(hojeD.getDate());
    const mC = +C.slice(5), aC = +C.slice(0, 4), mB = +B.slice(5), aB = +B.slice(0, 4), refC = p2(mC) + "/" + aC, ini = C + "-01";
    const blobs = { base: await arquivo(aBase.it), dep: await Promise.all(aDep.map((x) => arquivo(x.it))), fat: await arquivo(F.it), sdc: S ? await Promise.resolve().then(() => arquivo(S.it)).catch(() => null) : null };
    const total = blobs.base.size + blobs.dep.reduce((a, b) => a + b.size, 0) + blobs.fat.size + (blobs.sdc ? blobs.sdc.size : 0) || 1;
    let feito = 0; const avanca = (t) => (l) => prog(t, Math.min(0.99, (feito + l) / total));

    /* 1) mês base: quem pagou (chave ligação|cliente) */
    const hA = aBase.h.cab, iL = col(hA, "Nº Ligação"), iMes = col(hA, "Mês"), iAno = col(hA, "Ano"), iV = col(hA, "Vencimento"), iDc = col(hA, "Data Crédito"),
      iVa = col(hA, "Val. Autenticado"), iZ = col(hA, "Zona (Localidade)"), iCl = col(hA, "Classificação"), iCli = col(hA, "Cliente"), iT = col(hA, "Tipo Fatura"), iS = col(hA, "Situação Pagto");
    if ([iL, iMes, iAno, iV, iDc, iVa, iZ, iCli, iT, iS].some((i) => i < 0)) throw new Error("o Acompanhamento de Arrecadação não tem as colunas esperadas");
    // Chave = Nº da ligação (matrícula). O nome é só informação: se mudar depois, marca possível troca de titular.
    const base = new Map(); // ligação -> { l, c, z, nf (maior venc. NF mensal), pa (maior venc. parcela/avulsa), cl }
    await lerCsv(blobs.base, aBase.h, (f) => {
      if (!ZONAS_OK.has(zonaCod(f[iZ]))) return;
      if (!VALIDO.has(String(f[iS]).trim().toLowerCase()) || !(num(f[iVa]) > 0)) return;
      if (data(f[iDc]).slice(0, 7) !== B) return;
      const l = String(f[iL]).trim(), c = String(f[iCli]).trim(), v = data(f[iV]);
      let o = base.get(l);
      if (!o) { o = { l, c, z: U.zonaNome(f[iZ]), nf: "", pa: "", cl: "", tt: false }; base.set(l, o); }
      if (String(f[iT]).toUpperCase().indexOf("NOTA FISCAL MENSAL") >= 0) { if (v > o.nf) o.nf = v; } else if (v > o.pa) o.pa = v;
      if (!o.cl && iCl >= 0) o.cl = String(f[iCl] || "").trim();
    }, avanca("Lendo a arrecadação de " + MESES[mB - 1] + "..."));
    feito += blobs.base.size;
    if (!base.size) throw new Error("nenhum pagamento válido em " + MESES[mB - 1] + " nas zonas do painel");

    /* 2) mês da fatura em diante: pagou no mês? pago da referência C */
    const pagouMes = new Set(), pagoRef = new Map(); let corte = "";
    const nomeDif = (o, nome) => { nome = String(nome || "").trim(); if (nome && norm(nome) !== norm(o.c)) o.tt = true; };
    for (let j = 0; j < aDep.length; j++) {
      const a = aDep[j], h = a.h.cab, b = blobs.dep[j];
      const jL = col(h, "Nº Ligação"), jMes = col(h, "Mês"), jAno = col(h, "Ano"), jDc = col(h, "Data Crédito"), jVa = col(h, "Val. Autenticado"), jCli = col(h, "Cliente"), jS = col(h, "Situação Pagto");
      await lerCsv(b, a.h, (f) => {
        const k = String(f[jL]).trim(), o = base.get(k); if (!o) return;
        const va = num(f[jVa]); if (!VALIDO.has(String(f[jS]).trim().toLowerCase()) || !(va > 0)) return;
        nomeDif(o, f[jCli]);
        const dc = data(f[jDc]); if (dc > corte) corte = dc;
        if (a.mes === C && dc.slice(0, 7) === C) pagouMes.add(k);
        if (p2(+f[jMes]) + "/" + String(f[jAno]).trim() === refC) pagoRef.set(k, (pagoRef.get(k) || 0) + va);
      }, avanca("Lendo a arrecadação de " + MESES[+a.mes.slice(5) - 1] + "..."));
      feito += b.size;
    }

    /* 3) fatura do ciclo C, só das ligações da base */
    const ligs = new Set(base.keys()), fat = new Map(), hF = F.h.cab, fNome = col(hF, "Nome Cliente");
    const fL = col(hF, "N. da Ligacao"), fV = col(hF, "Valor Parcela"), fVe = col(hF, "Data de Vencimento"), fSl = col(hF, "Situacao Ligacao"), fCat = col(hF, "Categoria"),
      fB = col(hF, "Nome do Bairro"), fEnd = col(hF, "Endereco Ligacao"), fE = col(hF, "Situacao Lancamento");
    if ([fL, fV, fVe].some((i) => i < 0)) throw new Error("a Fatura de ciclo não tem as colunas esperadas");
    await lerCsv(blobs.fat, F.h, (f) => {
      const l = String(f[fL]).trim(); if (!ligs.has(l)) return;
      let o = fat.get(l);
      if (!o) { o = { s: 0, v: "", sl: f[fSl] || "", k: f[fCat] || "", b: f[fB] || "", a: f[fEnd] || "", e: f[fE] || "" }; fat.set(l, o); if (fNome >= 0) nomeDif(base.get(l), f[fNome]); }
      o.s += num(f[fV]); const v = data(f[fVe]); if (v > o.v) o.v = v;
    }, avanca("Lendo a fatura do ciclo " + p2(mC) + "/" + aC + "..."));
    feito += blobs.fat.size;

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
    const br = (iso) => iso ? iso.slice(8, 10) + "/" + iso.slice(5, 7) + "/" + iso.slice(0, 4) : "";
    const fimBase = new Date(Date.UTC(aB, mB, 0)).getUTCDate();
    const per = {
      ciclo: p2(mC) + "/" + String(aC).slice(2), cicloArq: p2(mC) + "-" + String(aC).slice(2), mesBase: MESES[mB - 1], mesAtual: MESES[mC - 1], abBase: AB[mB - 1], abAtual: AB[mC - 1],
      baseIni: "01/" + p2(mB), baseFim: p2(fimBase) + "/" + p2(mB) + "/" + aB, adiant: "01/" + p2(mC) + "/" + aC,
      corte: corte ? br(corte).slice(0, 5) : "", corteAno: br(corte),
      diaPos: corte ? br(new Date(Date.parse(corte + "T00:00:00Z") + 86400000).toISOString().slice(0, 10)).slice(0, 5) : "",
      sdcData: S ? sdcData : "", sdcDia: S ? sdcData.slice(0, 5) : "",
      fontes: [aBase.it.nome, ...aDep.map((a) => a.it.nome), F.it.nome].concat(S ? [S.it.nome] : []).map((n) => n.split("/").pop()),
      semMesAtual: !aAtu, sdcMotivo,
      // datas dos arquivos (modificação), para o aviso "bases atualizadas hoje?"; diario = precisa ser de hoje
      arqs: [{ tipo: "Arrecadação " + MESES[+id.arr[id.arr.length - 1].mes.slice(5) - 1], it: id.arr[id.arr.length - 1].it, diario: 1 },
        { tipo: "Fatura " + p2(mC) + "/" + String(aC).slice(2), it: F.it, diario: 0 }].concat(S ? [{ tipo: "Saldo de contas", it: S.it, diario: 1 }] : [])
        .map((a) => ({ tipo: a.tipo, nome: a.it.nome.split("/").pop(), diario: a.diario, mod: a.it.modificado ? dia(new Date(a.it.modificado)) : "" })),
    };
    const r = BE.agregar(linhas, { extra, clas, hoje: br(hoje), per, temSdc: !!S });
    prog("Pronto.", 1);
    return r;
  }

  /* chave de cache: arquivos usados + data de hoje (a situação muda de um dia para o outro) */
  async function assinatura(arquivos, hoje) {
    const id = await identificar(arquivos), it = [...id.arr, ...id.fat, ...id.sdc.slice(0, 1)].map((x) => x.it);
    if (!id.fat.length) return null;
    const h = hoje || new Date();
    return [h.getFullYear(), h.getMonth() + 1, h.getDate(), "bb2"].concat(it.map((i) => [i.nome, i.tamanho, i.modificado && +new Date(i.modificado)].join(":"))).join("|");
  }

  global.BasesBrutas = { montar, identificar, assinatura, ehSdcXlsx };
})(typeof window !== "undefined" ? window : globalThis);
