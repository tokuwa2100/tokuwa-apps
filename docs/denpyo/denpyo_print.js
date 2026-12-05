/* =====================================================================
   徳和工業 帳票部品（納品書・請求書・内訳書・見積書）
   集計表アプリ「画面で仕上げて印刷」と同じ見た目・同じ計算で、他のアプリからも使える。
   依存なし。使い方は denpyo_print_sample.html を参照。

   const r = Denpyo.render(doc);   // → { html, css, total, tax, pages }
   document.getElementById("print").innerHTML = r.html;  window.print();

   doc の形：
   {
     kind: "nouhin" | "seikyu" | "uchiwake" | "mitsumori",
     type: "core" | "joyou",           // 常用は法定福利費の決まりが違う（省略時 core）
     no: "0026001", dateText: "2026年11月30日", title: "（内訳書の件名）",
     to:   { name, keisho:"御中", person:"", zip, addr, tel, fax, code },
     from: { name, rep, zip, addr, tel, fax, reg, bank:["…","…"], holder, seikyuNote, nouhinNote },
     rows: [ { kind:"head", name:"現場名" },                         // 見出しの行（幅いっぱい）
             { name:"コア穿孔 φ75", spec:"L=200", qty:10, unit:"本", price:3500, memo:"", ddate:"", dno:"" } ],
     sums: [ { key:"keihi", name:"諸経費", amt:null }, ... ],        // 省略すると種類ごとの既定（請求書・見積書は無し）
     mc:   { core:0, keihi:0, fukuri:0, adj:0 },                     // コアの最低料金の日の固定額（通常は0）
     showTax: true, taxRate: 0.10, round: "切り捨て" | "四捨五入" | "切り上げ",
     ukeoi: { torikime, ruikei, rate, kibarai }                      // 請負（出来高）請求のときだけ
   }
   ===================================================================== */
(function (global) {
  const TITLE = { nouhin: "納品書", seikyu: "請求書", uchiwake: "内　訳　書", mitsumori: "御見積書" };
  const LEAD  = { nouhin: "毎度ありがとうございます。下記の通り御請求申し上げます。", seikyu: "毎度ありがとうございます。下記の通り御請求申し上げます。", mitsumori: "下記の通りお見積り申し上げます。" };
  const ROWS1 = { nouhin: 20, seikyu: 22, uchiwake: 19, mitsumori: 22 };   // 1枚目に入る行数（明細＋合計欄）
  const ROWSN = 30;                                                        // 2枚目以降
  const RATE_KEIHI = 0.10, RATE_FUKURI = 0.05, ADJ_UNIT = 1000;            // 諸経費・法定福利費・調整金額
  const JY_FUKURI_NINKU = 0.16, JY_FUKURI_OTHER = 0.085;                   // 常用：人工＋残業の16％／人工なしは8.5％

  const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const num = v => { if (v == null || v === "") return null; const t = String(v).normalize("NFKC").replace(/[,\s円¥￥]/g, "").replace(/[−ー―－]/g, "-"); const m = t.match(/-?\d+(\.\d+)?/); return m ? Number(m[0]) : null; };
  const yen = v => (v == null || v === "") ? "" : Number(v).toLocaleString();
  const qty = v => (v == null || v === "") ? "" : (Math.round(v * 100) / 100).toLocaleString(undefined, { maximumFractionDigits: 2 });

  const isLine  = r => r && r.kind !== "head";
  const isNinku = r => isLine(r) && (String(r.unit || "").trim() === "人工" || String(r.name || "").trim() === "常用");
  const isOt    = r => isLine(r) && /^残業/.test(String(r.name || "").trim());

  function defaultSums(doc) {
    if (doc.kind === "seikyu" || doc.kind === "mitsumori") return [];
    return doc.type === "joyou"
      ? [{ key: "keihi", name: "諸経費" }, { key: "fukuri", name: "法定福利費" }, { key: "adj", name: "調整金額" }, { key: "han", name: "交通費" }]
      : [{ key: "keihi", name: "諸経費" }, { key: "han", name: "搬入費" }, { key: "fukuri", name: "法定福利費" }, { key: "adj", name: "調整金額" }];
  }

  /* 金額の計算。sums の amt が入っている行はそのまま（手直し）、null の行は決まりで計算 */
  function calc(doc) {
    const d = doc;
    d.type = d.type || "core";
    d.mc = Object.assign({ core: 0, keihi: 0, fukuri: 0, adj: 0 }, d.mc || {});
    if (!d.sums) d.sums = defaultSums(d);
    d.sums.forEach(s => { if (s.qty == null) s.qty = 1; if (s.unit == null) s.unit = "式"; });
    let sub = 0;
    d.rows.forEach(r => { r.amt = (isLine(r) && r.qty != null && r.price != null) ? Math.round(num(r.qty) * num(r.price)) : null; if (r.amt != null) sub += r.amt; });
    d.sub = sub;
    const base = sub - d.mc.core;
    const lines = d.rows.filter(isLine), amts = lines.map(r => r.amt);
    const fukuriJoyou = () => {
      const hasN = lines.some((l, i) => isNinku(l) && amts[i] != null);
      if (hasN) { let b = 0; lines.forEach((l, i) => { if ((isNinku(l) || isOt(l)) && amts[i] != null) b += amts[i]; }); return Math.floor(b * JY_FUKURI_NINKU + 1e-9); }
      return Math.floor(sub * JY_FUKURI_OTHER + 1e-9);
    };
    d.sums.forEach(s => {
      if (!String(s.name || "").trim()) { s.amt = null; return; }
      if (s.fixed) return;                                   // 手で直した金額はそのまま
      if (s.key === "keihi")  s.amt = sub ? Math.floor(base * RATE_KEIHI + 1e-9) + d.mc.keihi : null;
      if (s.key === "fukuri") s.amt = !sub ? null : (d.type === "joyou" ? fukuriJoyou() : Math.floor(base * RATE_FUKURI + 1e-9) + d.mc.fukuri);
      if (s.key === "han" && s.amt === undefined) s.amt = null;
    });
    const g = k => { const s = d.sums.find(x => x.key === k); return s && s.amt ? s.amt : 0; };
    const adj = d.sums.find(x => x.key === "adj");
    if (adj && !adj.fixed && String(adj.name || "").trim()) {
      const rest = sub + g("keihi") + g("han") + g("fukuri") - (d.mc.core + d.mc.keihi + d.mc.fukuri);
      const m = (((rest % ADJ_UNIT) + ADJ_UNIT) % ADJ_UNIT) + d.mc.adj;
      adj.amt = (sub && m) ? -m : null;
    }
    d.total = sub ? sub + g("keihi") + g("han") + g("fukuri") + g("adj") : null;
    if (d.ukeoi) {                                           // 請負（出来高）請求：今回ご請求額＝出来高累計－既払金額
      const u = d.ukeoi, tk = num(u.torikime), kb = num(u.kibarai) || 0;
      let rk = num(u.ruikei), rt = num(u.rate);
      if (rk == null && tk != null && rt != null) rk = Math.round(tk * rt / 100);
      if (rk != null && tk && rt == null) rt = Math.round(rk / tk * 1000) / 10;
      u.ruikeiCalc = rk; u.rateCalc = rt; u.konkai = rk == null ? null : rk - kb;
      d.total = u.konkai;
    }
    const showTax = d.showTax != null ? d.showTax : (d.kind === "seikyu" || d.kind === "mitsumori");
    const rate = d.taxRate != null ? d.taxRate : 0.10;
    d.showTax = showTax;
    d.tax = (showTax && d.total != null) ? (d.round === "四捨五入" ? Math.round(d.total * rate) : d.round === "切り上げ" ? Math.ceil(d.total * rate - 1e-9) : Math.floor(d.total * rate + 1e-9)) : null;
    d.grand = d.total == null ? null : (showTax ? d.total + (d.tax || 0) : d.total);
    return d;
  }

  const CSS = `
.dp-sheet { width: 186mm; margin: 0 auto 1.5mm 0; padding: 0; box-sizing: border-box; font-family: "Yu Gothic", "Hiragino Sans", "Meiryo", sans-serif; font-size: 10.5pt; color: #000; background: #fff; line-height: 1.45; }
.dp-top { display: flex; justify-content: space-between; align-items: flex-end; border-bottom: 2px solid #000; padding-bottom: 3mm; }
.dp-ttl { font-size: 22pt; font-weight: 900; letter-spacing: .3em; }
.dp-meta { text-align: right; font-size: 10pt; }
.dp-party { display: flex; justify-content: space-between; gap: 8mm; margin-top: 4mm; }
.dp-to { flex: 1; font-size: 10pt; }
.dp-cname { font-size: 14pt; font-weight: 900; text-decoration: underline; text-underline-offset: 3px; }
.dp-pname { font-size: 12pt; font-weight: 700; margin-top: 1mm; }
.dp-code { font-size: 9pt; margin-top: 1mm; }
.dp-from { margin-left: auto; width: auto; max-width: 90mm; font-size: 9pt; line-height: 1.5; text-align: left; }
.dp-from b { font-size: 11pt; }
.dp-stamp { display: flex; gap: 3mm; margin-top: 2mm; justify-content: flex-end; }
.dp-stamp span { width: 16mm; height: 16mm; border: 1px solid #555; border-radius: 2mm; display: block; }
.dp-lead { margin-top: 4mm; font-size: 10pt; }
.dp-tbl { width: 100%; table-layout: fixed; border-collapse: collapse; margin-top: 2mm; font-size: 10pt; border: 1.2px solid #000; }
.dp-tbl th, .dp-tbl td { border: 1px solid #000; padding: 1.2mm 1.5mm; height: 6.4mm; box-sizing: border-box; vertical-align: middle; white-space: normal; overflow-wrap: anywhere; word-break: break-all; line-height: 1.3; }
.dp-tbl td:last-child, .dp-tbl th:last-child { border-right: 1.2px solid #000; }
.dp-tbl th { background: #eee; font-weight: 800; text-align: center; font-size: 9pt; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
.dp-tbl td.l { text-align: left; } .dp-tbl td.r { text-align: right; } .dp-tbl td.c { text-align: center; }
.dp-tbl td.money { font-variant-numeric: tabular-nums; white-space: nowrap; }
.dp-tbl tr.dp-s td { background: #fafafa; }
.dp-tbl tr { break-inside: avoid; page-break-inside: avoid; }
.dp-sk td:nth-child(1), .dp-sk td:nth-child(2) { font-size: 8.5pt; letter-spacing: -0.02em; }
.dp-foot { display: flex; justify-content: space-between; align-items: flex-end; margin-top: 3mm; gap: 6mm; }
.dp-note { flex: 1; font-size: 9pt; white-space: pre-wrap; }
.dp-tot { border: 2px solid #000; border-radius: 2mm; padding: 2mm 4mm; display: flex; align-items: baseline; gap: 6mm; white-space: nowrap; }
.dp-tot .dp-sub { font-size: 9pt; }
.dp-tot .dp-tl { font-weight: 900; font-size: 11pt; }
.dp-tot .dp-tv { font-weight: 900; font-size: 15pt; min-width: 34mm; text-align: right; font-variant-numeric: tabular-nums; }
.dp-bank { margin-top: 3mm; font-size: 9pt; border-top: 1px solid #000; padding-top: 1.5mm; }
.dp-page { break-before: page; page-break-before: always; }
.dp-top2 { border-bottom: 2px solid #000; padding-bottom: 1.5mm; margin-bottom: 3mm; text-align: right; font-size: 10pt; font-weight: 800; }
.dp-cont-note { text-align: right; font-size: 9pt; margin-top: 2mm; }
.dp-uk { border-collapse: collapse; margin: 3mm 0 0 auto; width: 60%; font-size: 10pt; }
.dp-uk th, .dp-uk td { border: 1px solid #000; padding: 1.2mm 2mm; white-space: nowrap; }
.dp-uk th { background: #eee; text-align: left; font-weight: 700; width: 22%; }
.dp-uk td.r { text-align: right; }
.dp-uk tr.dp-uk-now th, .dp-uk tr.dp-uk-now td { font-weight: 900; font-size: 11pt; }
@page { size: A4; margin: 14mm 12mm; }
@media print { .dp-sheet { width: auto; } }
`;

  /* 印刷用のHTMLを作る（1枚に入らなければ続きのページに分け、2枚目からは線とページ数だけ） */
  function render(doc) {
    const d = calc(doc);
    const kind = d.kind, isUchi = kind === "uchiwake", isSk = kind === "seikyu";
    const to = d.to || {}, fr = d.from || {};
    const keisho = to.keisho || "御中";
    let head = `<div class="dp-sheet">
  <div class="dp-top">
    <div class="dp-ttl">${esc(TITLE[kind] || kind)}</div>
    <div class="dp-meta">No.　${esc(d.no || "")}<br>${esc(d.dateText || "")}${isSk ? " 締切分" : ""}</div>
  </div>
  <div class="dp-party">
    <div class="dp-to">
      ${to.zip ? "〒" + esc(to.zip) + "<br>" : ""}${to.addr ? esc(to.addr) + "<br>" : ""}${to.tel ? "Tel : " + esc(to.tel) + (to.fax ? "　Fax : " + esc(to.fax) : "") + "<br>" : (to.fax ? "Fax : " + esc(to.fax) + "<br>" : "")}
      <span class="dp-cname">${esc(to.name || "")}</span>　${esc(keisho)}
      ${String(to.person || "").trim() ? `<div class="dp-pname">${esc(to.person)}　様</div>` : ""}
      ${to.code ? `<div class="dp-code">お客様コードNo. ${esc(to.code)}</div>` : ""}
    </div>
    <div class="dp-from">
      <b>${esc(fr.name || "")}</b><br>${esc(fr.rep || "")}<br>〒${esc(fr.zip || "")}　${esc(fr.addr || "")}<br>
      TEL. ${esc(fr.tel || "")}<br>FAX. ${esc(fr.fax || "")}<br>${fr.reg ? "登録番号：" + esc(fr.reg) : ""}
      <div class="dp-stamp"><span></span><span></span></div>
    </div>
  </div>
  <div class="dp-lead">${esc(isUchi ? (d.title || "") : (LEAD[kind] || ""))}</div>`;
    const cols = isUchi ? [5, 28, 17, 8, 7, 11, 12, 12] : isSk ? [12, 11, 31, 8, 7, 11, 12, 8] : [44, 9, 8, 12, 14, 13];
    const tblOpen = `<table class="dp-tbl${isSk ? " dp-sk" : ""}"><colgroup>${cols.map(w => `<col style="width:${w}%">`).join("")}</colgroup><tr>${isUchi ? "<th>№</th>" : ""}${isSk ? "<th>伝票日付</th><th>伝票No.</th>" : ""}<th>${isUchi ? "名　称" : "品番・品名"}</th>${isUchi ? "<th>規格・寸法</th>" : ""}<th>数量</th><th>単位</th><th>単価</th><th>金額</th><th>${isUchi ? "摘要" : "備考"}</th></tr>`;
    const ncol = cols.length;
    const trs = [], blank = [];
    let no = 0;
    d.rows.forEach(r => {
      const isHead = r.kind === "head";
      const nm = isUchi ? r.name : [r.name, r.spec].filter(Boolean).join("　");
      blank[trs.length] = !isHead && !String(r.name || "").trim() && r.qty == null && r.price == null && !String(r.memo || "").trim();
      if (isHead && !(isUchi && String(r.spec || "").trim())) { trs.push(`<tr><td class="l" colspan="${ncol}">${esc(nm)}</td></tr>`); return; }
      trs.push(`<tr>` + (isUchi ? `<td class="c">${isHead ? "" : ++no}</td>` : "")
        + (isSk ? `<td class="c">${esc(r.ddate || "")}</td><td class="c">${esc(r.dno || "")}</td>` : "")
        + `<td class="l">${esc(nm)}</td>` + (isUchi ? `<td class="l">${esc(r.spec || "")}</td>` : "")
        + `<td class="r">${isHead ? "" : qty(num(r.qty))}</td><td class="c">${isHead ? "" : esc(r.unit || "")}</td>`
        + `<td class="r">${isHead ? "" : yen(num(r.price))}</td><td class="r money">${yen(r.amt)}</td><td class="l">${esc(r.memo || "")}</td></tr>`);
    });
    d.sums.forEach(s => {
      const on = String(s.name || "").trim();
      trs.push(`<tr class="dp-s">` + (isUchi ? `<td></td>` : "") + (isSk ? `<td></td><td></td>` : "")
        + `<td class="l">${esc(s.name || "")}</td>` + (isUchi ? `<td></td>` : "")
        + `<td class="r">${on ? esc(s.qty) : ""}</td><td class="c">${on ? esc(s.unit) : ""}</td><td class="r">${yen(s.amt)}</td><td class="r money">${yen(s.amt)}</td><td></td></tr>`);
    });
    const uk = d.ukeoi;
    const ukeoiHtml = !uk ? "" : `<table class="dp-uk">
  <tr><th>取極金額</th><td class="r">${yen(num(uk.torikime))}</td><th>出来高率</th><td class="r">${uk.rateCalc == null ? "" : uk.rateCalc}％</td></tr>
  <tr><th>出来高累計</th><td class="r">${yen(uk.ruikeiCalc)}</td><th>既払金額</th><td class="r">${yen(num(uk.kibarai))}</td></tr>
  <tr class="dp-uk-now"><th>今回ご請求額</th><td class="r money" colspan="3">${yen(uk.konkai)}</td></tr></table>`;
    const note = isSk ? (fr.seikyuNote || "") : (d.showTax ? "" : (fr.nouhinNote || ""));
    const foot = ukeoiHtml + `<div class="dp-foot">
  <div class="dp-note">${esc(note)}</div>
  <div class="dp-tot">${d.showTax ? `<span class="dp-sub">税抜 ${yen(d.total)}　消費税 ${yen(d.tax)}</span>` : ""}<span class="dp-tl">合計</span><span class="dp-tv">${yen(d.grand)}</span></div>
</div>` + ((isSk && fr.bank && fr.bank.length) ? `<div class="dp-bank">${fr.bank.map(esc).join("　／　")}${fr.holder ? "　口座名義 " + esc(fr.holder) : ""}</div>` : "");
    // 枠行で1枚分を埋める（足りない分は空の行）
    const cap1 = (ROWS1[kind] || 20) - (uk ? 5 : 0);
    const emptyTr = `<tr>${"<td></td>".repeat(ncol)}</tr>`;
    while (trs.length < cap1) { blank[trs.length] = true; trs.push(emptyTr); }
    while (uk && trs.length > cap1 && blank[trs.length - 1]) trs.pop();
    if (trs.length <= cap1) return { html: head + tblOpen + trs.join("") + `</table>` + foot + `</div>`, css: CSS, total: d.total, tax: d.tax, grand: d.grand, pages: 1 };
    const pages = [trs.slice(0, cap1)];
    for (let i = cap1; i < trs.length; i += ROWSN) pages.push(trs.slice(i, i + ROWSN));
    let out = head + tblOpen + pages[0].join("") + `</table><div class="dp-cont-note">（次のページへ続く）</div></div>`;
    for (let p = 1; p < pages.length; p++) {
      out += `<div class="dp-sheet dp-page"><div class="dp-top2">${p + 1}／${pages.length} ページ</div>` + tblOpen + pages[p].join("") + `</table>` + (p === pages.length - 1 ? foot : `<div class="dp-cont-note">（次のページへ続く）</div>`) + `</div>`;
    }
    return { html: out, css: CSS, total: d.total, tax: d.tax, grand: d.grand, pages: pages.length };
  }

  /* 年度（5月始まり）の頭「00yy」と、№を共有から取る（Firebase compat の db を渡す） */
  function fiscalPrefix(date) { const y = (date.getMonth() + 1 >= 5) ? date.getFullYear() : date.getFullYear() - 1; return "00" + String(y % 100).padStart(2, "0"); }
  async function nextDocNo(db, kind, date) {
    const prefix = fiscalPrefix(date);
    const ref = db.collection("counters").doc("denpyo_" + kind + "_" + prefix);
    const n = await db.runTransaction(async tx => { const snap = await tx.get(ref); const n = ((snap.exists && Number(snap.data().n)) || 0) + 1; tx.set(ref, { n, updatedAt: new Date().toISOString() }); return n; });
    return prefix + String(n).padStart(3, "0");
  }

  global.Denpyo = { calc, render, CSS, fiscalPrefix, nextDocNo, TITLE };
})(typeof window !== "undefined" ? window : globalThis);
