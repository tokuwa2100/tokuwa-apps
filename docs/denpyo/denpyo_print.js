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
             { name:"コア穿孔 φ75", spec:"L=200", qty:10, unit:"本", price:3500, memo:"", ddate:"", dno:"" },
             { name:"諸経費", qty:1, unit:"式", amtFixed:30000 } ],                 // 単価なしで金額だけ（一式）は amtFixed
     sums: [ { key:"keihi", name:"諸経費", amt:null }, ... ],        // 省略すると種類ごとの既定（請求書・見積書は無し）
     mc:   { core:0, keihi:0, fukuri:0, adj:0 },                     // コアの最低料金の日の固定額（通常は0）
     fmt: { qty: { a: "r", d: "auto" }, price: { a: "r", d: 0 }, ... },  // 列ごとの寄せ方（l/c/r）と小数（"auto"・0・1・2）。name/spec/memo/qty/unit/price/amt。省略時は今の形
     showTax: true, taxRate: 0.10, round: "切り捨て" | "四捨五入" | "切り上げ",   // 徳和の決まり：納品書は false で固定、請求書は false が基本（選べば true）。必ず渡すこと
     ukeoi: { torikime, ruikei, rate, kibarai },                     // 請負（出来高）請求のときだけ
     mitsumori: {                                                     // 見積書のときだけ（省略時は既定値）
       kouji: "工事名", basho: "工事場所", kouki: "", shiharai: "ご相談", yuko: "3ヶ月",
       notes: ["①本見積は、平日昼間の作業を前提として算出しております。", "②発生材（コアガラ・泥水）の運搬・処分費は含まれておりません。"],
       taxIncluded: false,                                            // true なら御見積金額を税込にする
       seal: true, tanto: true                                         // 社印・担当印を入れる
     }
   }
   画像（ロゴ・QR・社印・担当印）は from.logo / from.qr / from.seal / from.tantoSeal で差し替えできる。省略時は公開URLのもの
   ===================================================================== */
(function (global) {
  const TITLE = { nouhin: "納品書", seikyu: "請求書", uchiwake: "内　訳　書", mitsumori: "御見積書" };
  const LEAD  = { nouhin: "毎度ありがとうございます。下記の通り御請求申し上げます。", seikyu: "毎度ありがとうございます。下記の通り御請求申し上げます。", mitsumori: "下記の通りお見積り申し上げます。" };
  const ROWS1 = { nouhin: 20, seikyu: 22, uchiwake: 19, mitsumori: 13 };   // 1枚目に入る行数（明細＋合計欄）
  const IMG = "https://tokuwa2100.github.io/tokuwa-apps/docs/denpyo/img/";
  const MI_DEFAULT = { kouji: "", basho: "", kouki: "", shiharai: "ご相談", yuko: "3ヶ月",
    notes: ["①本見積は、平日昼間の作業を前提として算出しております。", "②発生材（コアガラ・泥水）の運搬・処分費は含まれておりません。"],
    taxIncluded: false, seal: true, tanto: true };
  const JIGYO = ["□斫り解体工事", "□杭頭処理工", "□あと施工アンカー", "□引張試験", "□レントゲン検査", "□鉄筋探査", "□コア抜き", "□ウォールソー", "□ワイヤーソー", "□転石破砕", "□産業廃棄物収集運搬"];
  const ROWSN = 30;                                                        // 2枚目以降
  const RATE_KEIHI = 0.10, RATE_FUKURI = 0.05, ADJ_UNIT = 1000;            // 諸経費・法定福利費・調整金額
  const JY_FUKURI_NINKU = 0.16, JY_FUKURI_OTHER = 0.085;                   // 常用：人工＋残業の16％／人工なしは8.5％

  const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const num = v => { if (v == null || v === "") return null; const t = String(v).normalize("NFKC").replace(/[,\s円¥￥]/g, "").replace(/[−ー―－]/g, "-"); const m = t.match(/-?\d+(\.\d+)?/); return m ? Number(m[0]) : null; };
  const r2  = v => (v == null || !isFinite(v)) ? v : Math.round(v * 100) / 100;      // 数量・単価は小数点第2位まで
  const yen = v => (v == null || v === "") ? "" : r2(Number(v)).toLocaleString(undefined, { maximumFractionDigits: 2 });
  const qty = v => (v == null || v === "") ? "" : (Math.round(v * 100) / 100).toLocaleString(undefined, { maximumFractionDigits: 2 });

  /* 列ごとの表示（寄せ方 a: "l"左・"c"中央・"r"右、小数 d: "auto"＝最大2桁・0・1・2＝その桁にそろえる）。doc.fmt で変えられる */
  const FMT = { name: { a: "l" }, spec: { a: "l" }, memo: { a: "l" }, qty: { a: "r", d: "auto" }, unit: { a: "c" }, price: { a: "r", d: "auto" }, amt: { a: "r", d: 0 } };
  const fmtOf = doc => { const f = {}; Object.keys(FMT).forEach(k => { f[k] = Object.assign({}, FMT[k], (doc && doc.fmt && doc.fmt[k]) || {}); }); return f; };
  const digits = d => (d === "auto" || d == null || d === "") ? 2 : Math.max(0, Math.min(2, Number(d) || 0));
  const rnd = (v, d) => { if (v == null || !isFinite(v)) return v; const p = Math.pow(10, digits(d)); return Math.round(v * p) / p; };
  const fnum = (v, d) => { if (v == null || v === "" || !isFinite(Number(v))) return ""; const n = rnd(Number(v), d);
    return (d === "auto" || d == null || d === "") ? n.toLocaleString(undefined, { maximumFractionDigits: 2 }) : n.toLocaleString(undefined, { minimumFractionDigits: digits(d), maximumFractionDigits: digits(d) }); };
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
    const F = fmtOf(d);
    d.rows.forEach(r => {   // 数量×単価。単価が無いときは amtFixed（金額を直接入れたもの）
      const fx = num(r.amtFixed);
      if (r.subtotal) { r.amt = fx; return; }          // 小計の行（合計には足さない）
      r.amt = (isLine(r) && r.qty != null && r.price != null) ? rnd(rnd(num(r.qty), F.qty.d) * rnd(num(r.price), F.price.d), F.amt.d) : (isLine(r) && fx != null ? fx : null);
      if (r.amt != null) sub += r.amt;
    });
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
    // 合計欄は、行の種類（諸経費・搬入費・交通費・法定福利費・そのほか）にかかわらず、載っている行をすべて足す
    const others = () => d.sums.filter(x => x.key !== "adj" && String(x.name || "").trim() && x.amt).reduce((t, x) => t + x.amt, 0);
    const g = k => d.sums.filter(x => x.key === k && String(x.name || "").trim() && x.amt).reduce((t, x) => t + x.amt, 0);
    const adj = d.sums.find(x => x.key === "adj");
    if (adj && !adj.fixed && String(adj.name || "").trim()) {
      const rest = sub + others() - (d.mc.core + d.mc.keihi + d.mc.fukuri);
      const m = (((rest % ADJ_UNIT) + ADJ_UNIT) % ADJ_UNIT) + d.mc.adj;
      adj.amt = (sub && m) ? -m : null;
    }
    d.total = sub ? sub + others() + g("adj") : null;
    if (d.ukeoi) {                                           // 請負（出来高）請求：今回ご請求額＝出来高累計－既払金額
      const u = d.ukeoi, tk = num(u.torikime), kb = num(u.kibarai) || 0;
      let rk = num(u.ruikei), rt = num(u.rate);
      if (rk == null && tk != null && rt != null) rk = Math.round(tk * rt / 100);
      if (rk != null && tk && rt == null) rt = Math.round(rk / tk * 1000) / 10;
      u.ruikeiCalc = rk; u.rateCalc = rt; u.konkai = rk == null ? null : rk - kb;
      d.total = u.konkai;
    }
    if (d.kind === "mitsumori") d.mitsumori = Object.assign({}, MI_DEFAULT, d.mitsumori || {});
    const showTax = d.showTax != null ? d.showTax : (d.kind === "seikyu" || (d.kind === "mitsumori" && d.mitsumori.taxIncluded));
    const rate = d.taxRate != null ? d.taxRate : 0.10;
    d.showTax = showTax;
    d.tax = (showTax && d.total != null) ? (d.round === "四捨五入" ? Math.round(d.total * rate) : d.round === "切り上げ" ? Math.ceil(d.total * rate - 1e-9) : Math.floor(d.total * rate + 1e-9)) : null;
    d.grand = d.total == null ? null : (showTax ? d.total + (d.tax || 0) : d.total);
    return d;
  }

  const CSS = `
/* 表の決まりは「.dp-sheet の中」と指定して、読み込んだアプリ側の表の決まり（右詰め・太字など）に引っぱられないようにしている */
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
.dp-sheet .dp-tbl { width: 100%; table-layout: fixed; border-collapse: collapse; margin-top: 2mm; font-size: 10pt; border: 1.2px solid #000; }
.dp-sheet .dp-tbl th, .dp-sheet .dp-tbl td { border: 1px solid #000; text-align: left; font-weight: 400; padding: 1.2mm 1.5mm; height: 6.4mm; box-sizing: border-box; vertical-align: middle; white-space: normal; overflow-wrap: anywhere; word-break: break-all; line-height: 1.3; }
.dp-sheet .dp-tbl.dp-fit th, .dp-sheet .dp-tbl.dp-fit td { height: calc(6.4mm * var(--f, 1)); padding: calc(1.2mm * var(--f, 1)) 1.5mm; font-size: calc(10pt * var(--f, 1)); line-height: 1.25; }
.dp-sheet .dp-tbl.dp-fit th { font-size: calc(9pt * var(--f, 1)); }
.dp-sheet .dp-tbl td:last-child, .dp-sheet .dp-tbl th:last-child { border-right: 1.2px solid #000; }
.dp-sheet .dp-tbl th { background: #eee; font-weight: 800; text-align: center; font-size: 9pt; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
.dp-sheet .dp-tbl td.l { text-align: left; } .dp-sheet .dp-tbl td.r { text-align: right; } .dp-sheet .dp-tbl td.c { text-align: center; }
.dp-sheet .dp-tbl td.money { font-variant-numeric: tabular-nums; white-space: nowrap; }
.dp-sheet .dp-tbl tr.dp-s td { background: #fafafa; }
.dp-sheet .dp-tbl tr { break-inside: avoid; page-break-inside: avoid; }
.dp-sheet .dp-sk td:nth-child(1), .dp-sheet .dp-sk td:nth-child(2) { font-size: 8.5pt; letter-spacing: -0.02em; }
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
.dp-sheet .dp-uk { border-collapse: collapse; margin: 3mm 0 0 auto; width: 60%; font-size: 10pt; }
.dp-sheet .dp-uk th, .dp-sheet .dp-uk td { border: 1px solid #000; text-align: left; font-weight: 400; padding: 1.2mm 2mm; white-space: nowrap; }
.dp-sheet .dp-uk th { background: #eee; text-align: left; font-weight: 700; width: 22%; }
.dp-sheet .dp-uk td.r { text-align: right; }
.dp-sheet .dp-uk tr.dp-uk-now th, .dp-sheet .dp-uk tr.dp-uk-now td { font-weight: 900; font-size: 11pt; }
.dp-mi-party { display: flex; justify-content: space-between; gap: 6mm; margin-top: 3mm; align-items: flex-start; }
.dp-mi-to { flex: 1; font-size: 10pt; padding-top: 2mm; }
.dp-mi-to .dp-cname { font-size: 15pt; }
.dp-mi-from { width: 86mm; margin-top: 16mm; font-size: 9pt; line-height: 1.5; position: relative; }
.dp-mi-from .dp-co { display: flex; align-items: center; gap: 2mm; position: relative; width: max-content; }
.dp-mi-from .dp-co img.dp-logo { width: 11mm; height: 11mm; object-fit: contain; }
.dp-mi-from .dp-co b { font-size: 12.5pt; white-space: nowrap; }
.dp-mi-from .dp-co img.dp-seal { position: absolute; right: -21mm; top: 50%; transform: translateY(-50%); width: 30mm; height: 30mm; opacity: .9; }
.dp-mi-from .dp-tanto { position: absolute; right: 0; bottom: -6mm; width: 16mm; height: 17mm; border: 1px solid #555; font-size: 7pt; text-align: center; line-height: 1.2; padding-top: 0.5mm; box-sizing: border-box; background: #fff; }
.dp-mi-from .dp-tanto img { width: 13mm; height: 13mm; object-fit: contain; display: block; margin: 0 auto; }
.dp-sheet .dp-mi-box { width: 100%; border-collapse: collapse; margin-top: 3mm; font-size: 10pt; }
.dp-sheet .dp-mi-box th, .dp-sheet .dp-mi-box td { border: 1px solid #000; text-align: left; font-weight: 400; white-space: normal; padding: 1.2mm 2mm; }
.dp-sheet .dp-mi-box th { background: #eee; font-weight: 700; text-align: center; width: 20mm; white-space: nowrap; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
.dp-sheet .dp-mi-box td.amt { font-size: 16pt; font-weight: 900; text-align: right; font-variant-numeric: tabular-nums; }
.dp-sheet .dp-mi-box td.tax { font-size: 9pt; }
.dp-sheet .dp-mi-box th.sub { width: 18mm; font-weight: 700; }
.dp-mi-foot { display: flex; gap: 0; margin-top: 3mm; border: 1px solid #000; font-size: 9pt; }
.dp-mi-foot > div { padding: 1.5mm 2mm; }
.dp-mi-notes { flex: 1; border-right: 1px solid #000; white-space: pre-wrap; line-height: 1.6; min-height: 26mm; }
.dp-mi-jigyo { width: 58mm; border-right: 1px solid #000; line-height: 1.5; font-size: 7.5pt; }
.dp-mi-jigyo .dp-jg { display: flex; flex-wrap: wrap; }
.dp-mi-jigyo .dp-jg span { flex: 0 0 50%; white-space: nowrap; overflow: hidden; }
.dp-mi-qr { width: 22mm; display: flex; align-items: center; justify-content: center; }
.dp-mi-qr img { width: 19mm; height: 19mm; }
.dp-uc-head { display: grid; grid-template-columns: 1fr auto 1fr; align-items: end; padding-bottom: 1.5mm; font-size: 10pt; }
.dp-uc-head b { font-size: 16pt; letter-spacing: .4em; }
.dp-uc-head .r { text-align: right; }
.dp-uc-co { text-align: right; font-size: 9pt; margin-top: 1.5mm; }
@page { size: A4; margin: 14mm 12mm; }
@media print { .dp-sheet { width: auto; } }
`;

  /* 印刷用のHTMLを作る（1枚に入らなければ続きのページに分け、2枚目からは線とページ数だけ） */
  function render(doc) {
    const d = calc(doc);
    const kind = d.kind, isUchi = kind === "uchiwake", isSk = kind === "seikyu", isMi = kind === "mitsumori";
    const to = d.to || {}, fr = d.from || {}, mi = d.mitsumori || MI_DEFAULT;
    const keisho = to.keisho || "御中";
    let head;
    const attached = isUchi && d.attached;              // 見積書などの後ろに付ける内訳書（宛名・自社欄なしの簡単な見出し）
    if (attached) {
      head = `<div class="dp-sheet dp-page">
  <div class="dp-top">
    <div class="dp-ttl">内　訳　書</div>
    <div class="dp-meta">No.　${esc(d.no || "")}<br>${esc(d.title || "")}</div>
  </div>`;
    } else if (isMi) {
      const logo = fr.logo || (IMG + "logo.png"), qr = fr.qr || (IMG + "qr.png"), seal = fr.seal || (IMG + "shain.png"), tanto = fr.tantoSeal || (IMG + "tanto.png");
      const amount = d.grand;
      head = `<div class="dp-sheet">
  <div class="dp-top">
    <div class="dp-ttl">御 見 積 書</div>
    <div class="dp-meta">No.　${esc(d.no || "")}<br>${esc(d.dateText || "")}</div>
  </div>
  <div class="dp-mi-party">
    <div class="dp-mi-to">
      <span class="dp-cname">${esc(to.name || "")}</span>　${esc(keisho)}
      ${String(to.person || "").trim() ? `<div class="dp-pname">${esc(to.person)}　様</div>` : ""}
    </div>
    <div class="dp-mi-from">
      <div class="dp-co"><img class="dp-logo" src="${esc(logo)}" alt=""><b>${esc(fr.name || "")}</b>${mi.seal ? `<img class="dp-seal" src="${esc(seal)}" alt="">` : ""}</div>
      ${esc(fr.rep || "")}<br>〒${esc(fr.zip || "")}　${esc(fr.addr || "")}<br>
      TEL. ${esc(fr.tel || "")}　FAX. ${esc(fr.fax || "")}<br>${fr.reg ? "登録番号：" + esc(fr.reg) : ""}
      <div class="dp-tanto">担当${mi.tanto ? `<img src="${esc(tanto)}" alt="">` : ""}</div>
    </div>
  </div>
  <div class="dp-lead">下記の通りお見積いたします。</div>
  <table class="dp-mi-box">
    <tr><th>工事名</th><td colspan="3">${esc(mi.kouji || to.title || d.title || "")}</td></tr>
    <tr><th>工事場所</th><td colspan="3">${esc(mi.basho || "")}</td></tr>
    <tr><th rowspan="2">御見積金額</th><td rowspan="2" class="amt">${amount == null ? "" : "¥" + yen(amount)}</td><th class="sub">工期</th><td>${esc(mi.kouki || "")}</td></tr>
    <tr><th class="sub">支払い条件</th><td>${esc(mi.shiharai || "")}</td></tr>
    <tr><td colspan="2" class="tax">${mi.taxIncluded ? `御見積金額には消費税（¥${yen(d.tax)}）を含みます。（税抜 ¥${yen(d.total)}）` : "御見積金額には消費税は含まれておりません。"}</td><th class="sub">有効期限</th><td>${esc(mi.yuko || "")}</td></tr>
  </table>`;
    } else head = `<div class="dp-sheet">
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
    if (attached) head = head.replace(/<div class="dp-lead">[^<]*<\/div>$/, "");
    const hasSpec = isUchi || isMi;
    const cols = isUchi ? [5, 28, 17, 8, 7, 11, 12, 12] : isMi ? [31, 18, 8, 7, 11, 13, 12] : isSk ? [12, 11, 31, 8, 7, 11, 12, 8] : [44, 9, 8, 12, 14, 13];
    const tblOpen = `<table class="dp-tbl${isSk ? " dp-sk" : ""}"><colgroup>${cols.map(w => `<col style="width:${w}%">`).join("")}</colgroup><tr>${isUchi ? "<th>№</th>" : ""}${isSk ? "<th>伝票日付</th><th>伝票No.</th>" : ""}<th>${isUchi ? "名　称" : isMi ? "名称" : "品番・品名"}</th>${isUchi ? "<th>規格・寸法</th>" : isMi ? "<th>仕様</th>" : ""}<th>数量</th><th>単位</th><th>単価</th><th>金額</th><th>${isUchi ? "摘要" : "備考"}</th></tr>`;
    const ncol = cols.length;
    const trs = [], blank = [];
    let no = 0;
    const F = fmtOf(d), A = k => F[k].a;
    d.rows.forEach(r => {
      const isHead = r.kind === "head";
      const nm = hasSpec ? r.name : [r.name, r.spec].filter(Boolean).join("　");
      blank[trs.length] = !isHead && !String(r.name || "").trim() && r.qty == null && r.price == null && !String(r.memo || "").trim();
      if (isHead && !(hasSpec && String(r.spec || "").trim())) { trs.push(`<tr><td class="l" colspan="${ncol}">${esc(nm)}</td></tr>`); return; }
      trs.push(`<tr${r.subtotal ? ' class="dp-s"' : ""}>` + (isUchi ? `<td class="c">${(isHead || r.subtotal) ? "" : ++no}</td>` : "")
        + (isSk ? `<td class="c">${esc(r.ddate || "")}</td><td class="c">${esc(r.dno || "")}</td>` : "")
        + `<td class="${A("name")}">${esc(nm)}</td>` + (hasSpec ? `<td class="${A("spec")}">${esc(r.spec || "")}</td>` : "")
        + `<td class="${A("qty")}">${isHead ? "" : fnum(num(r.qty), F.qty.d)}</td><td class="${A("unit")}">${isHead ? "" : esc(r.unit || "")}</td>`
        + `<td class="${A("price")}">${isHead ? "" : fnum(num(r.price), F.price.d)}</td><td class="${A("amt")} money">${fnum(r.amt, F.amt.d)}</td><td class="${A("memo")}">${esc(r.memo || "")}</td></tr>`);
    });
    // 明細と合計欄（諸経費など）の間の空いた行を、1枚に収まるところまで詰める（空き行のせいで2枚にならないように）
    if (!attached) {
      const capFit = (ROWS1[kind] || 20) - (d.ukeoi ? 5 : 0);
      while (trs.length + d.sums.length > capFit && trs.length && blank[trs.length - 1]) trs.pop();
    }
    d.sums.forEach(s => {
      const on = String(s.name || "").trim();
      trs.push(`<tr class="dp-s">` + (isUchi ? `<td></td>` : "") + (isSk ? `<td></td><td></td>` : "")
        + `<td class="${A("name")}">${esc(s.name || "")}</td>` + (hasSpec ? `<td></td>` : "")
        + `<td class="${A("qty")}">${on ? esc(s.qty) : ""}</td><td class="${A("unit")}">${on ? esc(s.unit) : ""}</td><td class="${A("price")}">${s.price != null && s.price !== "" ? fnum(num(s.price), F.price.d) : fnum(s.amt, F.amt.d)}</td><td class="${A("amt")} money">${fnum(s.amt, F.amt.d)}</td><td></td></tr>`);
    });
    if (attached) {
      // 見積書などに付ける内訳書：どのページも同じ簡単な形（「内訳書」と、右に見積No.・ページ数だけ。宛名・社名なし）。1ページ30行
      const per = ROWSN, blankTr = `<tr>${"<td></td>".repeat(ncol)}</tr>`, pgs = [];
      for (let i = 0; i < Math.max(trs.length, 1); i += per) pgs.push(trs.slice(i, i + per));
      const last = pgs[pgs.length - 1]; while (last.length < per) last.push(blankTr);
      const html = pgs.map((rows, pi) => `<div class="dp-sheet dp-page">
  <div class="dp-uc-head"><span></span><b>内　訳　書</b><span class="r">${d.no ? "見積No. " + esc(d.no) + "　" : ""}${pi + 1}／${pgs.length} ページ</span></div>` + tblOpen + rows.join("") + `</table><div class="dp-uc-co">${esc(fr.name || "")}</div></div>`).join("");
      return { html, css: CSS, total: d.total, tax: null, grand: d.total, pages: pgs.length };
    }
    const uk = d.ukeoi;
    const ukeoiHtml = !uk ? "" : `<table class="dp-uk">
  <tr><th>取極金額</th><td class="r">${yen(num(uk.torikime))}</td><th>出来高率</th><td class="r">${uk.rateCalc == null ? "" : uk.rateCalc}％</td></tr>
  <tr><th>出来高累計</th><td class="r">${yen(uk.ruikeiCalc)}</td><th>既払金額</th><td class="r">${yen(num(uk.kibarai))}</td></tr>
  <tr class="dp-uk-now"><th>今回ご請求額</th><td class="r money" colspan="3">${yen(uk.konkai)}</td></tr></table>`;
    // 合計の横の注記。税抜きの請求書には「消費税は別途」の注記（納品書と同じ文）も出す
    const note = isSk ? [fr.seikyuNote, d.showTax ? "" : fr.nouhinNote].map(x => String(x || "").trim()).filter(Boolean).join("\n") : (d.showTax ? "" : (fr.nouhinNote || ""));
    const qrSrc = fr.qr || (IMG + "qr.png");
    const foot = isMi ? `<div class="dp-mi-foot">
  <div class="dp-mi-notes"><b>備考</b>\n${esc((mi.notes || []).join("\n"))}</div>
  <div class="dp-mi-jigyo"><b>【事業内容】</b><div class="dp-jg">${JIGYO.map(x => `<span>${esc(x)}</span>`).join("")}</div></div>
  <div class="dp-mi-qr"><img src="${esc(qrSrc)}" alt=""></div>
</div>` : ukeoiHtml + `<div class="dp-foot">
  <div class="dp-note">${esc(note)}</div>
  <div class="dp-tot">${d.showTax ? `<span class="dp-sub">税抜 ${yen(d.total)}　消費税 ${yen(d.tax)}</span>` : ""}<span class="dp-tl">${esc(d.totalLabel || "合計")}</span><span class="dp-tv">${yen(d.grand)}</span></div>
</div>` + (attached ? `<div style="text-align:right;font-size:9pt;margin-top:2mm;">${esc(fr.name || "")}</div>` : "") + ((isSk && fr.bank && fr.bank.length) ? `<div class="dp-bank">${fr.bank.map(esc).join("　／　")}${fr.holder ? "　口座名義 " + esc(fr.holder) : ""}</div>` : "");
    // 枠行で1枚分を埋める（足りない分は空の行）
    const cap1 = attached ? ROWSN : (ROWS1[kind] || 20) - (uk ? 5 : 0);
    const emptyTr = `<tr>${"<td></td>".repeat(ncol)}</tr>`;
    while (trs.length < cap1) { blank[trs.length] = true; trs.push(emptyTr); }
    while (uk && trs.length > cap1 && blank[trs.length - 1]) trs.pop();
    // 1枚分を少し超えるだけ（25％まで）なら、行の高さと文字を少し詰めて1枚に収める。それでも超えるときは、明細の途中の空き行も外して試す
    if (!attached && trs.length > cap1) {
      const maxN = Math.floor(cap1 * 1.25);
      let fit = trs;
      if (fit.length > maxN) fit = trs.filter((t, i) => !blank[i]);
      if (fit.length <= maxN) {
        const f = Math.min(1, cap1 / fit.length);
        const open = tblOpen.replace('<table class="dp-tbl', `<table style="--f:${f.toFixed(3)}" class="dp-tbl dp-fit`);
        return { html: head + open + fit.join("") + `</table>` + foot + `</div>`, css: CSS, total: d.total, tax: d.tax, grand: d.grand, pages: 1 };
      }
    }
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

  global.Denpyo = { calc, render, CSS, fiscalPrefix, nextDocNo, TITLE, FMT };
})(typeof window !== "undefined" ? window : globalThis);
