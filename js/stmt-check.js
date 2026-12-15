/* 거래명세서 ↔ 전산 입고 · 단가표 대조 (stmt-check.html)
   - 거래명세서: 업체가 보낸 PDF(글자 있는 것), 엑셀, 스캔 PDF·사진(이 브라우저 안에서 글자 읽기), 붙여 넣은 글자
     업체마다 양식이 달라도 한 줄에서 "수량 × 단가 = 금액"이 맞는 숫자 세 개를 찾아 품목 줄로 읽는다.
     예) 필룩스 "4 11402-00077-0 RING 18 C/T GRAY B-1000S EA 51,300 56 2,872,800 26/12/15"
         한솔   "1 M4973190113BP IB LAM WIRE HARNESS PCS 20,000 0.8026 16,052.00"
         연호(엑셀) "1 SMW200-H03G 800 48 38,400 3,840 F1(10/19)"
   - 전산 입고 엑셀(ERP "입고.xls"): 품목코드 · 품목명 · 입고일자 · 입고수량 · 단가 · 거래처명 · 거래처 품목코드 …
   - 단가표(선택): 업체 단가표 엑셀. 동가 연동 구간표(명보 "연동단가표")는 이번 달 동가를 넣으면 그 구간 단가를 쓴다.
   - 품목 맞추기: 거래처 품목코드가 같으면 바로, 아니면 품명 낱말(X→*, 색상 약어, 띄어쓰기 무시)로 가장 비슷한 것.
     화면에서 고친 짝은 이 PC에 기억한다.
   - 파일은 브라우저 밖으로 나가지 않는다 */
"use strict";
const SC = { stmts: [], erp: [], erpFiles: [], tables: [], view: [] };
const SC_MAP_LS = "stmt_match_v1";      // 내가 고친 짝: "업체|명세서 품목" → ERP 품목코드
const SC_TBL_LS = "stmt_price_tables_v1";
const SC_DONGGA_LS = "stmt_dongga_v1";
const SC_OUR = /대아|디이텍|DAE-?A|D\.?E\.?\s*TECH/i;
const SC_ALIAS = [[/J\.?S\.?T|제이에스티/i, "제이에스티"], [/FEELUX|필룩스/i, "필룩스"], [/MB\s*CABLE|명보/i, "명보"], [/HANSOL|한솔/i, "한솔"], [/YEONHO|연호/i, "연호"], [/KET|한국단자/i, "한국단자"]];
const SC_UNITS = /^(EA|PCS|PC|M|MTR|SET|KG|ROLL|RL|BOX|BX|개)$/i;

// ---------------------------------------------------------------- 글자 · 숫자
const scNum = (t) => {   // "51,300" "0.8026" "16,052.00" → 숫자, 아니면 null (스캔 글자의 "20,000]" "|56" 같은 테두리 글자는 뗀다)
  const s = String(t).replace(/[원₩$]/g, "").replace(/^[|\[\](){}]+|[|\[\](){}]+$/g, "");
  if (!/^-?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$/.test(s)) return null;
  return Number(s.replace(/,/g, ""));
};
const scDate = (s) => {   // "2026년 12월 17일" "26/12/15" "2026-12-15" "2026.12.15" "26/12/15" → "2026-12-15"
  s = String(s || "");
  let m = s.match(/(20\d\d)\s*[년.\-/]\s*(\d{1,2})\s*[월.\-/]\s*(\d{1,2})/);
  if (m) return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
  m = s.match(/(?:^|[^\d])(\d\d)\/(\d{1,2})\/(\d{1,2})(?![\d])/);
  if (m && +m[2] <= 12 && +m[3] <= 31) return `20${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
  return "";
};
const scYmd = (v) => {
  if (v instanceof Date && !isNaN(v)) { const d = dayOf(v); return fmtDate(d); }
  if (typeof v === "number" && v > 30000 && v < 80000) { const d = new Date(Math.round((v - 25569) * 864e5)); return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`; }
  return scDate(v);
};
const scMd = (s) => (/^\d{4}-\d\d-\d\d$/.test(s || "") ? `${+s.slice(5, 7)}/${+s.slice(8)}` : s || "");
const scFmt = (n) => (n == null || n === "" || isNaN(n) ? "" : Number(n).toLocaleString("en-US", { maximumFractionDigits: 4 }));
const scCode = (s) => clean(s).toUpperCase().replace(/[^0-9A-Z]/g, "");
const SC_SYN = { BLUE: "BLU", BL: "BLU", GRAY: "GRY", GREY: "GRY", GR: "GRN", GREEN: "GRN", GN: "GRN", WHITE: "WHT", WH: "WHT", BLACK: "BLK", BK: "BLK", RE: "RED", YELLOW: "YEL", YE: "YEL", ORANGE: "ORG", BROWN: "BRN", VIOLET: "VIO", CLEAR: "CLR" };
const SC_DROP = new Set(["M", "EA", "PCS", "FEELUX", "YEONHO", "KET", "JST", "MBCABLE", "THE", "OF", "C", "T", "CT"]);
function scTokens(s) {   // 품명 → 낱말 목록. "TR 36X23X15 C/T RED G5A (M)" = "TR 36*23*15 G5A C/T RED(M)"
  const t = clean(s).toUpperCase().replace(/Ø|Φ|φ/g, " ").replace(/(\d)\s*[X*×]\s*(?=\d)/g, "$1 ").replace(/#/g, " ");
  const out = [];
  for (const w of t.split(/[^0-9A-Z가-힣.]+/)) {
    for (const p of w.match(/[A-Z가-힣]+|\d+(?:\.\d+)?/g) || []) {
      const q = SC_SYN[p] || p;
      if (!SC_DROP.has(q)) out.push(q);
    }
  }
  return out;
}
function scSim(a, b) {   // 0~1. b(전산 품명) 낱말이 a(명세서 품명)에 얼마나 들어 있나 + 서로 겹침
  if (!a.length || !b.length) return 0;
  const cnt = (arr) => { const m = new Map(); arr.forEach((x) => m.set(x, (m.get(x) || 0) + 1)); return m; };
  const A = cnt(a), B = cnt(b); let inter = 0;
  for (const [k, n] of B) inter += Math.min(n, A.get(k) || 0);
  const contain = inter / b.length, jac = inter / (a.length + b.length - inter);
  // 숫자 낱말이 하나라도 어긋나면(18 ↔ 28) 크게 깎는다
  const numsB = b.filter((x) => /^\d/.test(x)), numMiss = numsB.filter((x) => !A.has(x)).length;
  return Math.max(0, 0.7 * contain + 0.3 * jac - 0.25 * numMiss);
}
const scVendorKey = (v) => { const s = clean(v); for (const [re, k] of SC_ALIAS) if (re.test(s)) return k; return normName(s).replace(/^케이에이치/, ""); };
const scSameVendor = (a, b) => { if (!a || !b) return false; const x = scVendorKey(a), y = scVendorKey(b); return !!x && !!y && (x === y || x.includes(y) || y.includes(x)); };

// ---------------------------------------------------------------- 거래명세서 → 품목 줄
const SC_HEADLINE = /품\s*목\s*(코\s*드|명)|품\s*명|규\s*격|단\s*가|Item-?No|Article|Description|Qty|Quantity/i;
const SC_TOTAL = /소\s*계|합\s*계|총\s*계|공급가액|부\s*가|TOTAL|Sub\s*-?total|VAT/i;
function scItemFromLine(line) {   // 한 줄에서 수량·단가·금액을 찾는다. 없으면 null
  const tok = line.trim().split(/\s+/).filter(Boolean);
  const nums = []; tok.forEach((t, i) => { const n = scNum(t); if (n != null) nums.push({ i, n }); });
  for (let k = 0; k + 2 < nums.length; k++) {
    const q = nums[k].n, a = nums[k + 2].n, ok = (p) => Math.abs(q * p - a) <= Math.max(1.01, a * 0.002);
    let p = nums[k + 1].n;
    if (!(q > 0 && p > 0 && a > 0)) continue;
    if (!ok(p) && Number.isInteger(p)) {   // 스캔 글자에서 소수점이 빠진 단가("0.8026" → "08026")
      for (let d = 1; d <= 6 && !ok(p); d++) if (ok(nums[k + 1].n / 10 ** d)) p = nums[k + 1].n / 10 ** d;
    }
    if (!ok(p)) continue;
    if (nums[k + 1].i !== nums[k].i + 1 || nums[k + 2].i !== nums[k + 1].i + 1) continue;   // 셋이 붙어 있어야 한다
    let head = tok.slice(0, nums[k].i);
    if (head.length > 1 && /^\d{1,3}$/.test(head[0])) head = head.slice(1);           // 맨 앞 No.
    let unit = "";
    while (head.length && SC_UNITS.test(head[head.length - 1])) unit = head.pop();
    const code = head.find((w) => /^[0-9A-Z][0-9A-Z\-]{5,}$/i.test(w) && /\d{3}/.test(w) && (/-/.test(w) || (/[A-Z]/i.test(w) && /\d/.test(w)))) || "";
    const rest = tok.slice(nums[k + 2].i + 1).join(" ");
    return { code, name: head.join(" "), unit, qty: q, price: p, amt: a, date: scDate(rest), note: rest };
  }
  return null;
}
function scSplitBlocks(lines) {   // 한 PDF에 다른 회사 앞 명세서가 같이 있으면 대아홀딩스 것만 남긴다
  const blocks = []; let cur = [];
  for (const l of lines) {
    if (/거\s*래\s*명\s*세\s*서/.test(l) && cur.some((x) => scItemFromLine(x))) { blocks.push(cur); cur = []; }
    cur.push(l);
  }
  if (cur.length) blocks.push(cur);
  return blocks.map((b) => {
    const to = b.find((l) => /귀\s*중/.test(l));
    const toName = to ? to.split(/귀\s*중/)[0].trim() : "";
    return { lines: b, to: toName, ours: !to || SC_OUR.test(to) };
  });
}
function scParseText(text, src) {   // → [{src, vendor, date, cur, items[], dropped}]
  const lines = String(text).split(/\r?\n/).map((l) => l.replace(/\s+/g, " ").trim()).filter(Boolean);
  const out = [];
  for (const b of scSplitBlocks(lines)) {
    const items = []; let pending = [], last = null;
    for (const l of b.lines) {
      const it = scItemFromLine(l);
      if (SC_TOTAL.test(l) && !(it && it.name && !SC_TOTAL.test(it.name))) { pending = []; last = null; continue; }
      if (it) {
        // 품명이 위 줄로 넘어간 경우(필룩스: 위 "RING 28 X 13 C/T GRAY" / 아래 "(M)")
        const words = it.name.replace(it.code, "").trim();
        if (pending.length && (!/[A-Z가-힣]{2}/i.test(words) || words.split(" ").length <= 1 || /^[A-Z]-?\d+[A-Z]?$/i.test(words))) it.name = (it.code ? it.code + " " : "") + pending[pending.length - 1] + " " + words;
        else if (pending.length && pending[pending.length - 1].split(" ").length >= 2 && !it.code) it.name = pending[pending.length - 1] + " " + it.name;
        items.push(it); last = it; pending = []; continue;
      }
      if (SC_HEADLINE.test(l) || /귀\s*중|등록번호|사업자|주\s*소|대표|TEL|FAX/i.test(l)) { pending = []; last = null; continue; }
      if (!/[A-Z0-9가-힣]/i.test(l)) continue;
      if (last && l.split(" ").length <= 2 && l.length <= 12) { last.name += " " + l; continue; }   // "(M)" "5A (M)" 같은 꼬리
      pending.push(l); if (pending.length > 2) pending.shift();
      last = null;
    }
    const all = b.lines.join("\n");
    const date = scDate(b.lines.find((l) => /납품|출고|거래일|일\s*자|Date/i.test(l) && scDate(l)) || "") || (items.find((x) => x.date) || {}).date || scDate(all);
    const cur = /USD|US\$/i.test(all) ? "USD" : "KRW";
    if (!items.length) continue;
    out.push({ src, vendor: scGuessVendor(all), date, cur, items, to: b.to, ours: b.ours });
  }
  return out;
}
function scGuessVendor(text) {   // 전산 입고의 거래처 이름 중 글에 나오는 것, 없으면 별칭
  const t = normName(text), names = uniq(SC.erp.map((r) => r.vendor)).filter(Boolean);
  let best = "";
  for (const v of names) { const k = scVendorKey(v); if (k.length >= 2 && t.includes(k) && k.length > scVendorKey(best).length) best = v; }
  if (best) return best;
  for (const [re, k] of SC_ALIAS) if (re.test(text) && k !== "대아") return k;
  return "";
}
function scSheetItems(rows) {   // 엑셀 명세서: 머리글(품명·수량·단가)이 있으면 그 칸으로, 없으면 줄 글자로
  const H = (v) => clean(v).replace(/\s+/g, "").toUpperCase();
  for (let i = 0; i < Math.min(30, rows.length); i++) {
    const h = (rows[i] || []).map(H), f = (re) => h.findIndex((x) => re.test(x));
    const cName = f(/^(품명|품목명|품명및규격|ITEMNAME|ITEMNM|DESCRIPTION|제품명)/), cQty = f(/^(수량|의뢰수량|출고수량|납품수량|미마감수량|QTY|QUANTITY)/), cPrice = f(/^(단가|UNITPRICE|PRICE)/);
    if (cName < 0 || cQty < 0 || cPrice < 0) continue;
    const cCode = f(/^(품목코드|품번|ITEMCODE|ITEMCD|PARTNO)/), cAmt = f(/^(금액|공급가액|원화금액|AMOUNT)/), cSpec = f(/^규격/), cDate = f(/(출고일|출하일|납품일|일자|DATE)/), cNote = f(/^비고/);
    const items = [];
    for (let r = i + 1; r < rows.length; r++) {
      const row = rows[r] || [], name = clean(row[cName]), qty = toNum(row[cQty]), price = toNum(row[cPrice]);
      if (!name || SC_TOTAL.test(name) || !(qty > 0)) continue;
      items.push({ code: cCode >= 0 ? clean(row[cCode]) : "", name: name + (cSpec >= 0 && clean(row[cSpec]) ? " " + clean(row[cSpec]) : ""), unit: "", qty, price,
        amt: cAmt >= 0 ? toNum(row[cAmt]) || qty * price : qty * price, date: cDate >= 0 ? scYmd(row[cDate]) : "", note: cNote >= 0 ? clean(row[cNote]) : "" });
    }
    if (items.length) return { items, text: rows.slice(0, i).map((r) => (r || []).map(clean).join(" ")).join("\n") };
  }
  return null;
}
async function scPdfText(buf) {   // pdf.js 글자 → 줄(같은 높이끼리)
  const pdf = await pdfjsLib.getDocument({ data: buf }).promise, pages = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const tc = await (await pdf.getPage(p)).getTextContent(), rows = [];
    for (const it of tc.items) {
      if (!it.str || !it.str.trim()) continue;
      const y = it.transform[5], x = it.transform[4];
      let row = rows.find((r) => Math.abs(r.y - y) < 2.5);
      if (!row) rows.push(row = { y, parts: [] });
      row.parts.push({ x, s: it.str });
    }
    rows.sort((a, b) => b.y - a.y);
    pages.push(rows.map((r) => r.parts.sort((a, b) => a.x - b.x).map((q) => q.s.trim()).join(" ")).join("\n"));
  }
  return { text: pages.join("\n"), pdf };
}
// 스캔본: 페이지를 그림으로 그려 이 브라우저 안에서 글자를 읽는다(tesseract.js). 글자 자료만 내려받고 파일은 밖으로 보내지 않는다.
let scOcrLib = null;
function scLoadOcr() {
  if (window.Tesseract) return Promise.resolve();
  return scOcrLib || (scOcrLib = new Promise((ok, no) => {
    const s = document.createElement("script"); s.src = "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js";
    s.onload = ok; s.onerror = () => no(new Error("글자 읽기 도구를 불러오지 못했습니다(인터넷 연결 확인)")); document.head.appendChild(s);
  }));
}
async function scOcr(images, onMsg) {
  await scLoadOcr();
  const w = await Tesseract.createWorker("kor+eng", 1, { logger: (m) => m.status === "recognizing text" && onMsg && onMsg(Math.round(m.progress * 100)) });
  await w.setParameters({ preserve_interword_spaces: "1" });
  const out = [];
  for (const im of images) out.push((await w.recognize(im)).data.text);
  await w.terminate();
  return out.join("\n");
}
async function scPdfImages(pdf) {
  const out = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p), vp = page.getViewport({ scale: 2.5 }), cv = document.createElement("canvas");
    cv.width = vp.width; cv.height = vp.height;
    await page.render({ canvasContext: cv.getContext("2d"), viewport: vp }).promise; out.push(cv);
  }
  return out;
}
async function scReadStmtFile(f, msg) {
  const ext = f.name.split(".").pop().toLowerCase(), buf = await f.arrayBuffer();
  if (ext === "pdf") {
    const { text, pdf } = await scPdfText(new Uint8Array(buf));
    let got = scParseText(text, f.name);
    if (!got.length && text.replace(/\s/g, "").length < 40) {   // 글자 없는 스캔본
      msg(`⏳ ${f.name}: 스캔본이라 글자를 읽는 중... (처음 한 번은 1분쯤 걸립니다)`);
      const t2 = await scOcr(await scPdfImages(pdf), (p) => msg(`⏳ ${f.name}: 글자 읽는 중 ${p}%`));
      got = scParseText(t2, f.name); got.forEach((s) => { s.ocr = true; s.raw = t2; });
    } else got.forEach((s) => { s.raw = text; });
    return got;
  }
  if (ext === "txt") return scParseText(new TextDecoder().decode(buf), f.name).map((s) => ({ ...s, raw: "" }));
  if (/^(png|jpe?g|bmp|gif|webp|tiff?)$/.test(ext)) {
    msg(`⏳ ${f.name}: 사진 글자를 읽는 중...`);
    const t = await scOcr([f], (p) => msg(`⏳ ${f.name}: 글자 읽는 중 ${p}%`));
    return scParseText(t, f.name).map((s) => ({ ...s, ocr: true, raw: t }));
  }
  const wb = XLSX.read(buf, { type: "array", cellDates: true }), out = [];
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn), si = scSheetItems(rows);
    if (si) { const all = si.text + "\n" + rows.map((r) => (r || []).map(clean).join(" ")).join("\n"); out.push({ src: `${f.name}`, vendor: scGuessVendor(all), date: scDate(all), cur: /USD/i.test(all) ? "USD" : "KRW", items: si.items, ours: true }); continue; }
    out.push(...scParseText(rows.map((r) => (r || []).map((v) => (typeof v === "number" ? String(v) : clean(v))).join(" ")).join("\n"), f.name));
  }
  return out;
}

// ---------------------------------------------------------------- 전산 입고 엑셀
const SC_ERP_COL = {
  code: ["품목코드"], name: ["품목명△", "품목명"], spec: ["규격", "규격△"], date: ["입고일자", "입고일"], qty: ["입고수량"], price: ["단가"], master: ["Master단가"],
  amt: ["입고금액"], cur: ["화폐단위"], vendor: ["거래처명"], vcode: ["거래처품목코드"], po: ["발주번호"], so: ["수주번호"], cust: ["수주처품목코드"],
};
async function scReadErp(f) {
  const wb = XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true }), out = [];
  const H = (v) => clean(v).replace(/\s+/g, "").toUpperCase();
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn);
    for (let i = 0; i < Math.min(15, rows.length); i++) {
      const h = (rows[i] || []).map(H), c = {};
      for (const [k, names] of Object.entries(SC_ERP_COL)) c[k] = h.findIndex((x) => names.map(H).includes(x));
      if (c.qty < 0 || c.name < 0 || c.vendor < 0) continue;
      for (let r = i + 1; r < rows.length; r++) {
        const row = rows[r] || [], g = (k) => (c[k] >= 0 ? row[c[k]] : "");
        const name = clean(g("name")), qty = toNum(g("qty"));
        if (!name || !qty) continue;
        out.push({ code: clean(g("code")) || name, name, spec: clean(g("spec")), date: scYmd(g("date")), qty, price: toNum(g("price")), master: toNum(g("master")),
          amt: toNum(g("amt")) || qty * toNum(g("price")), cur: clean(g("cur")) || "KRW", vendor: clean(g("vendor")), vcode: clean(g("vcode")), po: clean(g("po")), so: clean(g("so")), cust: clean(g("cust")), file: f.name });
      }
      break;   // 시트마다 머리글 한 번
    }
    if (out.length) break;   // 첫 표만(Sheet2 요약 중복 제외)
  }
  return out;
}

// ---------------------------------------------------------------- 단가표
function scReadTable(rows, file) {   // → {kind:"band"|"plain", items:[{name, price?, bands?}]}
  const H = (v) => clean(v).replace(/\s+/g, "");
  for (let i = 0; i < Math.min(30, rows.length); i++) {
    const h = rows[i] || [];
    const bandCols = [];
    h.forEach((v, j) => { const m = clean(v).replace(/\s+/g, "").match(/^([\d,]+)~([\d,]+)$/); if (m) bandCols.push({ j, lo: toNum(m[1]), hi: toNum(m[2]) }); });
    const cName = h.findIndex((v) => /제품명|품명|품목명|NAME|규격|SPEC/i.test(H(v)) && !/^SPEC$/i.test(H(v)));
    if (bandCols.length >= 3 && cName >= 0) {
      const items = [];
      for (let r = i + 1; r < rows.length; r++) {
        const row = rows[r] || [], name = clean(row[cName]);
        if (!name) continue;
        const bands = bandCols.map((b) => ({ lo: b.lo, hi: b.hi, p: toNum(row[b.j]) })).filter((b) => b.p > 0);
        if (bands.length >= 3) items.push({ name, bands });
      }
      if (items.length) return { file, kind: "band", items };
    }
    const cPrice = (() => { let k = -1; h.forEach((v, j) => { if (/^(단가|판가|현재단가|조정단가|적용단가|UNITPRICE|PRICE)$/i.test(H(v))) k = j; }); return k; })();
    if (cName >= 0 && cPrice >= 0) {
      const items = [];
      for (let r = i + 1; r < rows.length; r++) {
        const row = rows[r] || [], name = clean(row[cName]), p = toNum(row[cPrice]);
        if (name && p > 0) items.push({ name, price: p });
      }
      if (items.length) return { file, kind: "plain", items };
    }
  }
  return null;
}
async function scReadPriceFile(f) {
  const wb = XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true });
  const guessV = scGuessVendor(f.name) || (SC_ALIAS.find(([re]) => re.test(f.name)) || [])[1] || "";
  // 시트가 여러 장이면(지난 단가표가 쌓인 파일) 동가 구간표 > 맨 뒤 시트 순서로 하나를 쓴다
  const found = wb.SheetNames.map((sn) => scReadTable(sheetRows(wb, sn), f.name)).map((t, i) => t && { ...t, sheet: wb.SheetNames[i] }).filter(Boolean);
  const t = found.find((x) => x.kind === "band") || found[found.length - 1];
  return t ? { ...t, vendor: guessV, at: new Date().toISOString() } : null;
}
function scTablePrice(t, name, dongga) {   // 명세서 품명에 맞는 단가표 단가(동가 구간표는 동가로 구간 고르기)
  let best = null, bs = 0;
  const a = scTokens(name);
  for (const it of t.items) { const s = scSim(a, scTokens(it.name)); if (s > bs) { bs = s; best = it; } }
  if (!best || bs < 0.6) return null;
  if (t.kind === "plain") return { price: best.price, name: best.name, why: `${t.vendor || ""} 단가표` };
  if (!dongga) return { price: null, name: best.name, why: "동가를 넣으면 구간 단가가 나옵니다" };
  const b = best.bands.find((x) => dongga >= x.lo && dongga <= x.hi + 0.999);
  return b ? { price: b.p >= 10 ? Math.round(b.p) : Math.round(b.p * 100) / 100, name: best.name, why: `동가 ${scFmt(dongga)} → ${scFmt(b.lo)}~${scFmt(b.hi)} 구간` } : { price: null, name: best.name, why: `동가 ${scFmt(dongga)} 구간이 단가표에 없음` };
}

// ---------------------------------------------------------------- 맞추기 · 비교
const scMapKey = (vendor, it) => `${scVendorKey(vendor)}|${scCode(it.code) || scTokens(it.name).join(" ")}`;
function scCandidates(st, it, pool) {   // 명세서 한 줄 → 전산 품목 후보(점수순)
  const map = store.get(SC_MAP_LS, {}), mk = map[scMapKey(st.vendor, it)];
  const items = new Map();
  for (const r of pool) if (!items.has(r.code)) items.set(r.code, r);
  const a = scTokens(it.name), c = scCode(it.code) || scCode(it.name.split(" ")[0]);
  const out = [];
  for (const [code, r] of items) {
    let s;
    if (mk && mk === code) s = 2;
    else if (c && c.length >= 5 && [r.vcode, r.code, r.cust].some((x) => scCode(x) === c)) s = 1.5;
    else {
      s = Math.max(scSim(a, scTokens(r.name)), r.vcode ? scSim(a, scTokens(r.vcode)) : 0);
      if (s > 0.3 && pool.some((x) => x.code === code && x.qty === it.qty)) s += 0.08;
      if (s > 0.3 && Math.abs(r.price - it.price) < 1e-6) s += 0.05;
    }
    out.push({ code, r, s });
  }
  return out.sort((x, y) => y.s - x.s);
}
function scRange() {
  const a = $("scFrom").value, b = $("scTo").value;
  return { from: a || "0000", to: b || "9999" };
}
function scAutoRange() {   // 명세서 날짜(가장 이른 날) ~ 가장 늦은 날 + 3일
  const ds = SC.stmts.map((s) => s.date).filter(Boolean).sort();
  if (!ds.length) { $("scFrom").value = ""; $("scTo").value = ""; return; }
  $("scFrom").value = ds[0]; $("scTo").value = fmtDate(addDays(parseISO(ds[ds.length - 1]), 3));
}
function scCompare() {
  const rg = scRange(), dongga = toNum($("scDongga").value);
  const inRange = (r) => !r.date || (r.date >= rg.from && r.date <= rg.to);
  const rows = [], usedErp = new Set(), byKey = new Map();
  SC.stmts.forEach((st, si) => {
    if (st.off) return;
    const vend = SC.erp.filter((r) => scSameVendor(r.vendor, st.vendor));
    const pool = (vend.length ? vend : SC.erp).filter(inRange);
    st.items.forEach((it, ii) => {
      const cands = scCandidates(st, it, pool), top = cands[0];
      const none = store.get(SC_MAP_LS, {})[scMapKey(st.vendor, it)] === "-";
      const m = !none && top && top.s >= 0.55 ? top : null;
      const key = `${scVendorKey(st.vendor)}|${m ? m.code : "?" + si + "-" + ii}`;
      let g = byKey.get(key);
      if (!g) {
        g = { key, vendor: st.vendor || (m ? m.r.vendor : ""), code: m ? m.code : "", erpName: m ? m.r.name : "", lines: [], sq: 0, samt: 0, cands: cands.slice(0, 6), score: m ? m.s : 0, cur: st.cur };
        byKey.set(key, g); rows.push(g);
      }
      const tp = SC.tables.filter((t) => !t.vendor || scSameVendor(t.vendor, st.vendor)).map((t) => scTablePrice(t, it.name, dongga)).find(Boolean) || null;
      g.lines.push({ ...it, si, ii, src: st.src, sdate: st.date, tp });
      g.sq += it.qty; g.samt += it.amt;
    });
  });
  for (const g of rows) {
    const er = g.code ? SC.erp.filter((r) => r.code === g.code && scSameVendor(r.vendor, g.vendor || r.vendor) && inRange(r)) : [];
    er.forEach((r) => usedErp.add(r));
    g.erp = er; g.eq = er.reduce((a, r) => a + r.qty, 0); g.eamt = er.reduce((a, r) => a + r.amt, 0);
    const prices = uniq(er.map((r) => r.price)); g.eprice = prices.length ? prices[0] : null; g.eprices = prices;
    if (!g.eprices.length && g.code) { const any = SC.erp.find((r) => r.code === g.code); if (any) g.eprice = any.price; }
    const sp = uniq(g.lines.map((l) => l.price)); g.sprice = sp[0]; g.sprices = sp;
    const tps = g.lines.map((l) => l.tp).filter((t) => t && t.price != null); g.tprice = tps.length ? tps[0].price : null; g.tpWhy = (g.lines.find((l) => l.tp) || {}).tp;
    const same = (a, b) => a == null || b == null || Math.abs(a - b) < (b >= 10 ? 0.5 : 1e-6);
    const priceBad = g.lines.some((l) => !same(l.price, g.eprice) || g.eprices.some((p) => !same(l.price, p)) || (l.tp && l.tp.price != null && !same(l.price, l.tp.price)));
    const priceDiff = (l) => (g.tprice != null ? l.price - g.tprice : g.eprice != null ? l.price - g.eprice : 0);
    g.pdiff = g.lines.reduce((a, l) => a + priceDiff(l) * l.qty, 0);
    g.st = !g.code ? "nomatch" : !er.length ? "noerp" : priceBad ? "price" : Math.abs(g.sq - g.eq) > 1e-6 ? "qty" : "ok";
  }
  // 명세서에 없는 입고(같은 업체·같은 기간)
  const vendors = uniq(SC.stmts.filter((s) => !s.off && s.vendor).map((s) => s.vendor));
  const extra = new Map();
  for (const r of SC.erp) {
    if (usedErp.has(r) || !inRange(r) || !vendors.some((v) => scSameVendor(v, r.vendor))) continue;
    const k = r.vendor + "|" + r.code; let g = extra.get(k);
    if (!g) extra.set(k, g = { key: "x" + k, vendor: r.vendor, code: r.code, erpName: r.name, lines: [], sq: 0, samt: 0, erp: [], eq: 0, eamt: 0, eprice: r.price, eprices: [r.price], st: "nostmt", cands: [], cur: r.cur, pdiff: 0 });
    g.erp.push(r); g.eq += r.qty; g.eamt += r.amt;
  }
  SC.view = [...rows, ...extra.values()];
  return SC.view;
}
const SC_ST = {
  price: { t: "단가 다름", cls: "neg", ord: 0 }, qty: { t: "수량 다름", cls: "neg", ord: 1 }, noerp: { t: "전산 입고 없음", cls: "dif", ord: 2 },
  nomatch: { t: "품목 못 찾음", cls: "dif", ord: 3 }, nostmt: { t: "명세서에 없음", cls: "dif", ord: 4 }, ok: { t: "일치", cls: "", ord: 9 },
};

// ---------------------------------------------------------------- 화면
function scMsg(t, warn) { const el = $("scMsg"); el.textContent = t || ""; el.className = warn ? "warn" : "mut"; }
async function scAddStmts(files) {
  for (const f of files) {
    try {
      const got = await scReadStmtFile(f, scMsg);
      const mine = got.filter((s) => s.ours), other = got.filter((s) => !s.ours);
      if (other.length) toast(`${f.name}: 다른 회사 앞 명세서 ${other.length}장(${other.map((s) => s.to).join(", ")})은 뺐습니다`);
      if (!mine.length) { scMsg(`⚠ ${f.name}: 품목 줄(수량 × 단가 = 금액)을 찾지 못했습니다. 글자를 아래 칸에 붙여 넣어 보세요.`, true); continue; }
      SC.stmts.push(...mine); scMsg(`✅ ${f.name}: ${mine.reduce((a, s) => a + s.items.length, 0)}줄 읽음${mine.some((s) => s.ocr) ? " (스캔본 글자 읽기 — 숫자를 한 번 눈으로 확인하세요)" : ""}`);
    } catch (e) { console.error(e); scMsg(`⚠ ${f.name}: 읽지 못했습니다 (${e.message || e})`, true); }
  }
  scAutoRange(); scRender();
}
async function scAddErp(files) {
  for (const f of files) {
    try {
      const rs = await scReadErp(f);
      if (!rs.length) { toast(`${f.name}: 입고수량·품목명·거래처명 칸을 찾지 못했습니다`); continue; }
      SC.erp.push(...rs); SC.erpFiles.push(f.name);
    } catch (e) { console.error(e); toast(`${f.name}: 읽지 못했습니다 (${e.message || e})`); }
  }
  SC.stmts.forEach((s) => { if (!s.vendorSet) s.vendor = scGuessVendor(s.raw || s.items.map((i) => i.name).join(" ") + " " + s.src) || s.vendor; });
  scRender();
}
async function scAddTables(files) {
  for (const f of files) {
    try {
      const t = await scReadPriceFile(f);
      if (!t) { toast(`${f.name}: 품명·단가(또는 동가 구간) 칸을 찾지 못했습니다`); continue; }
      SC.tables = SC.tables.filter((x) => x.file !== t.file); SC.tables.push(t);
    } catch (e) { console.error(e); toast(`${f.name}: 읽지 못했습니다 (${e.message || e})`); }
  }
  store.set(SC_TBL_LS, SC.tables); scRender();
}
function scRenderInputs() {
  const vendors = uniq(SC.erp.map((r) => r.vendor)).filter(Boolean).sort();
  $("scStmtList").innerHTML = SC.stmts.length ? `<table class="grid"><tr><th>쓰기</th><th>파일</th><th>업체</th><th>날짜</th><th>줄</th><th>금액</th></tr>` + SC.stmts.map((s, i) =>
    `<tr${s.off ? ' class="gone"' : ""}><td><input type="checkbox" data-st-on="${i}"${s.off ? "" : " checked"}></td><td>${esc(s.src)}${s.ocr ? ' <span class="tag no">스캔 글자</span>' : ""}</td>`
    + `<td><input list="scVendors" data-st-v="${i}" value="${esc(s.vendor || "")}" placeholder="업체 이름" style="width:14em"></td>`
    + `<td><input type="date" data-st-d="${i}" value="${esc(s.date || "")}"></td><td class="n">${s.items.length}</td><td class="n">${scFmt(s.items.reduce((a, x) => a + x.amt, 0))} ${s.cur === "USD" ? "USD" : ""}</td></tr>`).join("") + `</table>`
    + `<datalist id="scVendors">${vendors.map((v) => `<option value="${esc(v)}">`).join("")}</datalist>` : "";
  $("scErpName").textContent = SC.erpFiles.length ? `${SC.erpFiles.join(", ")} · ${SC.erp.length}줄` : "아직 없음";
  $("dropScErp").classList.toggle("has", SC.erp.length > 0);
  $("scTblList").innerHTML = SC.tables.map((t, i) => `<div class="row" style="gap:6px"><span class="tag">${t.kind === "band" ? "동가 구간표" : "단가표"}</span> ${esc(t.file)}${t.sheet ? ` (${esc(t.sheet)})` : ""} · ${t.items.length}품목 · 업체 <input list="scVendors" data-tb-v="${i}" value="${esc(t.vendor || "")}" style="width:10em"> <button class="sm" data-tb-del="${i}">빼기</button></div>`).join("");
  $("scDonggaRow").style.display = SC.tables.some((t) => t.kind === "band") ? "" : "none";
}
function scRender() {
  scRenderInputs();
  const out = $("scOut"), sum = $("scSum");
  if (!SC.stmts.length) { out.innerHTML = ""; sum.innerHTML = "거래명세서를 넣으면 여기 나옵니다."; $("scBtns").style.display = "none"; return; }
  if (!SC.erp.length) {
    sum.innerHTML = `명세서 <b>${SC.stmts.reduce((a, s) => a + s.items.length, 0)}</b>줄을 읽었습니다. <span class="warn">전산 입고 엑셀을 넣으면 수량·단가를 맞춰 봅니다.</span>`;
    out.innerHTML = `<table class="grid"><tr><th>파일</th><th>품목코드</th><th>품명</th><th>수량</th><th>단가</th><th>금액</th><th>단가표</th></tr>` + SC.stmts.flatMap((s) => s.items.map((it) => {
      const tp = SC.tables.map((t) => scTablePrice(t, it.name, toNum($("scDongga").value))).find(Boolean);
      const bad = tp && tp.price != null && Math.abs(tp.price - it.price) >= (tp.price >= 10 ? 0.5 : 1e-6);
      return `<tr class="${bad ? "neg" : ""}"><td>${esc(s.src)}</td><td>${esc(it.code)}</td><td>${esc(it.name)}</td><td class="n">${scFmt(it.qty)}</td><td class="n">${scFmt(it.price)}</td><td class="n">${scFmt(it.amt)}</td><td>${tp ? (tp.price != null ? `<b>${scFmt(tp.price)}</b> ` : "") + `<span class="hint">${esc(tp.why)}</span>` : ""}</td></tr>`;
    })).join("") + `</table>`;
    $("scBtns").style.display = "none"; return;
  }
  const v = scCompare(), all = $("scAll").checked;
  const cnt = (k) => v.filter((g) => g.st === k).length;
  const bad = v.filter((g) => g.st !== "ok");
  sum.innerHTML = `대조 <b>${v.length}</b>품목 · 일치 <b>${cnt("ok")}</b> · <span class="${cnt("price") ? "warn" : ""}">단가 다름 <b>${cnt("price")}</b></span> · <span class="${cnt("qty") ? "warn" : ""}">수량 다름 <b>${cnt("qty")}</b></span>`
    + ` · 전산 입고 없음 <b>${cnt("noerp")}</b> · 품목 못 찾음 <b>${cnt("nomatch")}</b> · 명세서에 없음 <b>${cnt("nostmt")}</b>`
    + `<div class="hint">명세서 금액 <b>${scFmt(v.reduce((a, g) => a + g.samt, 0))}</b> · 전산 입고 금액 <b>${scFmt(v.reduce((a, g) => a + g.eamt, 0))}</b> · 입고일 ${esc(scMd($("scFrom").value) || "처음")} ~ ${esc(scMd($("scTo").value) || "끝")}</div>`;
  const rows = (all ? v : bad).slice().sort((a, b) => SC_ST[a.st].ord - SC_ST[b.st].ord);
  const tr = (g) => {
    const s = SC_ST[g.st], ln = g.lines;
    const sel = g.lines.length ? `<select data-g="${esc(g.key)}" title="품목이 잘못 맞았으면 여기서 고르세요. 이 PC에 기억합니다"><option value="">(맞는 품목 없음)</option>${g.cands.filter((c) => c.s > 0.15 || c.code === g.code).map((c) => `<option value="${esc(c.code)}"${c.code === g.code ? " selected" : ""}>${esc(c.r.name)} · ${esc(c.code)}</option>`).join("")}</select>` : `${esc(g.erpName)} <span class="hint">${esc(g.code)}</span>`;
    const pr = (x) => `${scFmt(x)}`;
    const qd = g.sq - g.eq;
    return `<tr class="${s.cls}"><td><b>${s.t}</b></td><td>${esc(g.vendor)}</td><td>${ln.length ? ln.map((l) => esc(l.name)).filter((x, i, a) => a.indexOf(x) === i).join("<br>") : '<span class="hint">—</span>'}</td>`
      + `<td>${sel}</td><td class="n">${ln.length ? scFmt(g.sq) : ""}</td><td class="n">${g.erp.length ? scFmt(g.eq) : ""}</td><td class="n">${ln.length && g.erp.length && qd ? `<b>${qd > 0 ? "+" : ""}${scFmt(qd)}</b>` : ""}</td>`
      + `<td class="n">${g.sprices ? g.sprices.map(pr).join(", ") : ""}</td><td class="n">${g.eprices && g.eprices.length ? g.eprices.map(pr).join(", ") : g.eprice != null ? `<span class="hint">${pr(g.eprice)}</span>` : ""}</td>`
      + `<td class="n">${g.tprice != null ? pr(g.tprice) : ""}${g.tpWhy ? `<div class="hint">${esc(g.tpWhy.why)}</div>` : ""}</td><td class="n">${g.pdiff ? `<b>${g.pdiff > 0 ? "+" : ""}${scFmt(Math.round(g.pdiff * 100) / 100)}</b>` : ""}</td>`
      + `<td>${esc(uniq(ln.map((l) => scMd(l.date || l.sdate))).join(", "))}${g.erp.length ? ` → ${esc(uniq(g.erp.map((r) => scMd(r.date))).join(", "))}` : ""}</td></tr>`;
  };
  out.innerHTML = rows.length ? `<table class="grid"><tr><th>상태</th><th>업체</th><th>명세서 품명</th><th>전산 품목</th><th>명세서 수량</th><th>입고 수량</th><th>수량 차이</th><th>명세서 단가</th><th>전산 단가</th><th>단가표</th><th>금액 차이<br><span class="hint">(단가 차이×수량)</span></th><th>출고 → 입고일</th></tr>` + rows.map(tr).join("") + `</table>`
    : `<div class="box ok">✅ 모두 일치합니다 (${v.length}품목).</div>`;
  $("scBtns").style.display = "";
  $("btnScMail").disabled = !bad.some((g) => g.lines.length);
  workLog("stmt", SC.stmts.map((s) => s.src).join(","), `거래명세서 대조 ${v.length}품목 · 차이 ${bad.length}`);
}
function scOnChange(e) {
  const t = e.target;
  if (t.dataset.stOn != null) { SC.stmts[+t.dataset.stOn].off = !t.checked; scRender(); }
  else if (t.dataset.stV != null) { const s = SC.stmts[+t.dataset.stV]; s.vendor = t.value.trim(); s.vendorSet = true; scRender(); }
  else if (t.dataset.stD != null) { SC.stmts[+t.dataset.stD].date = t.value; scAutoRange(); scRender(); }
  else if (t.dataset.tbV != null) { SC.tables[+t.dataset.tbV].vendor = t.value.trim(); store.set(SC_TBL_LS, SC.tables); scRender(); }
  else if (t.dataset.g != null) {
    const g = SC.view.find((x) => x.key === t.dataset.g); if (!g) return;
    const map = store.get(SC_MAP_LS, {});
    for (const l of g.lines) { const st = SC.stmts[l.si]; map[scMapKey(st.vendor, l)] = t.value || "-"; }
    store.set(SC_MAP_LS, map); scRender();
  }
}

// ---------------------------------------------------------------- 받기: 엑셀 · 확인 메일 초안
function scXlsx() {
  const v = SC.view, H = ["상태", "업체", "명세서 품명", "명세서 품목코드", "전산 품목코드", "전산 품명", "명세서 수량", "입고 수량", "수량 차이", "명세서 단가", "전산 단가", "단가표 단가", "단가표 근거", "금액 차이(단가차이×수량)", "명세서 금액", "입고 금액", "출고일", "입고일", "발주번호", "명세서 파일"];
  const row = (g) => [SC_ST[g.st].t, g.vendor, uniq(g.lines.map((l) => l.name)).join(" / "), uniq(g.lines.map((l) => l.code)).join(" / "), g.code, g.erpName, g.lines.length ? g.sq : "", g.erp.length ? g.eq : "", g.lines.length && g.erp.length ? g.sq - g.eq : "",
    (g.sprices || []).join(", "), (g.eprices || []).join(", "), g.tprice != null ? g.tprice : "", g.tpWhy ? g.tpWhy.why : "", Math.round((g.pdiff || 0) * 100) / 100, g.samt, g.eamt,
    uniq(g.lines.map((l) => l.date || l.sdate)).join(", "), uniq(g.erp.map((r) => r.date)).join(", "), uniq(g.erp.map((r) => r.po)).join(", "), uniq(g.lines.map((l) => l.src)).join(", ")];
  const font = { name: "맑은 고딕", sz: 10 }, bd = { top: { style: "thin" }, bottom: { style: "thin" }, left: { style: "thin" }, right: { style: "thin" } };
  const sheet = (list) => {
    const aoa = [H, ...list.map(row)], ws = XLSX.utils.aoa_to_sheet(aoa);
    for (let r = 0; r < aoa.length; r++) for (let c = 0; c < H.length; c++) {
      const a = XLSX.utils.encode_cell({ r, c }); if (!ws[a]) ws[a] = { t: "s", v: "" };
      const bad = r > 0 && list[r - 1].st !== "ok", red = r > 0 && (list[r - 1].st === "price" || list[r - 1].st === "qty");
      ws[a].s = { font: { ...font, bold: r === 0 || (bad && c === 0) }, border: bd, fill: r === 0 ? { patternType: "solid", fgColor: { rgb: "D9E1F2" } } : bad ? { patternType: "solid", fgColor: { rgb: red ? "FFC7CE" : "FFF2CC" } } : undefined };
      if (typeof ws[a].v === "number") ws[a].z = "#,##0.####";
    }
    ws["!cols"] = [12, 18, 34, 16, 14, 30, 11, 11, 10, 10, 10, 10, 26, 14, 14, 14, 11, 11, 18, 26].map((w) => ({ wch: w }));
    ws["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: H.length - 1 } }) };
    return ws;
  };
  const sorted = v.slice().sort((a, b) => SC_ST[a.st].ord - SC_ST[b.st].ord);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, sheet(sorted.filter((g) => g.st !== "ok")), "차이 내역");
  XLSX.utils.book_append_sheet(wb, sheet(sorted), "전체 대조");
  const lines = [["파일", "업체", "날짜", "품목코드", "품명", "단위", "수량", "단가", "금액", "비고"], ...SC.stmts.filter((s) => !s.off).flatMap((s) => s.items.map((it) => [s.src, s.vendor, it.date || s.date, it.code, it.name, it.unit, it.qty, it.price, it.amt, it.note]))];
  const ws3 = XLSX.utils.aoa_to_sheet(lines); ws3["!cols"] = [26, 18, 11, 16, 36, 6, 10, 10, 12, 20].map((w) => ({ wch: w }));
  XLSX.utils.book_append_sheet(wb, ws3, "명세서 읽은 줄");
  return new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx" }));
}
function scMailText(vendor, gs, dates) {
  const day = dates.length ? dates.map(scMd).join(", ") + " " : "";
  const L = ["안녕하세요", "", `${day}거래명세서 확인 중 아래 품목이 당사 내역과 달라 확인 부탁드립니다.`, ""];
  for (const g of gs) {
    const nm = uniq(g.lines.map((l) => l.name))[0] || g.erpName;
    if (g.st === "price") {
      const ref = g.tprice != null ? `단가표 ${scFmt(g.tprice)}` : `발주 단가 ${scFmt(g.eprice)}`;
      L.push(`- ${nm}: 거래명세서 단가 ${g.sprices.map(scFmt).join(", ")} / ${ref}${g.tpWhy && g.tprice != null && /동가/.test(g.tpWhy.why) ? ` (${g.tpWhy.why})` : ""}`);
    } else if (g.st === "qty") L.push(`- ${nm}: 거래명세서 수량 ${scFmt(g.sq)} / 입고 수량 ${scFmt(g.eq)}`);
    else if (g.st === "noerp" || g.st === "nomatch") L.push(`- ${nm}: 거래명세서 수량 ${scFmt(g.sq)} (당사 입고 내역 확인 중)`);
  }
  L.push("", "감사합니다.");
  return L.join("\n");
}
function scEml(subject, body) {
  const b = (s) => b64str(s).replace(/(.{76})/g, "$1\r\n");
  return new Blob([["X-Unsent: 1", "MIME-Version: 1.0", "To: ", `Subject: =?UTF-8?B?${b64str(subject)}?=`, "Date: " + new Date().toUTCString(),
    'Content-Type: text/plain; charset="utf-8"', "Content-Transfer-Encoding: base64", "", b(body), ""].join("\r\n")], { type: "message/rfc822" });
}
const b64str = (s) => { const u = new TextEncoder().encode(s); let x = ""; for (let i = 0; i < u.length; i += 0x8000) x += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(x); };
function scMails() {
  const per = new Map();
  for (const g of SC.view) if (g.lines.length && ["price", "qty", "noerp", "nomatch"].includes(g.st)) { const k = g.vendor || "업체"; if (!per.has(k)) per.set(k, []); per.get(k).push(g); }
  return [...per].map(([vendor, gs]) => {
    const dates = uniq(gs.flatMap((g) => g.lines.map((l) => l.sdate || l.date)).filter(Boolean)).sort();
    return { vendor, subject: "대아홀딩스 거래명세서 확인 요청의 건", body: scMailText(vendor, gs, dates) };
  });
}

// ---------------------------------------------------------------- 시작
function initStmtCheck() {
  if (window.pdfjsLib) pdfjsLib.GlobalWorkerOptions.workerSrc = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
  SC.tables = store.get(SC_TBL_LS, []);
  $("scDongga").value = store.get(SC_DONGGA_LS, "") || "";
  bindDrop("dropScStmt", "scStmtFiles", "scStmtName"); bindDrop("dropScErp", "scErpFiles", "scErpName"); bindDrop("dropScTbl", "scTblFiles", "scTblName");
  $("scStmtFiles").addEventListener("change", (e) => { const fs = [...e.target.files]; e.target.value = ""; scAddStmts(fs); });
  $("scErpFiles").addEventListener("change", (e) => { const fs = [...e.target.files]; e.target.value = ""; scAddErp(fs); });
  $("scTblFiles").addEventListener("change", (e) => { const fs = [...e.target.files]; e.target.value = ""; scAddTables(fs); });
  $("btnScPaste").addEventListener("click", () => {
    const t = $("scPaste").value; if (!t.trim()) return toast("거래명세서 글자를 먼저 붙여 넣으세요");
    const got = scParseText(t, "붙여 넣은 글자").filter((s) => s.ours);
    if (!got.length) return scMsg("⚠ 붙여 넣은 글자에서 품목 줄(수량 × 단가 = 금액)을 찾지 못했습니다.", true);
    SC.stmts.push(...got); $("scPaste").value = ""; scMsg(`✅ 붙여 넣은 글자에서 ${got.reduce((a, s) => a + s.items.length, 0)}줄 읽음`); scAutoRange(); scRender();
  });
  $("btnScClear").addEventListener("click", () => { SC.stmts = []; SC.erp = []; SC.erpFiles = []; scMsg(""); scRender(); });
  $("scDongga").addEventListener("change", () => { store.set(SC_DONGGA_LS, $("scDongga").value); scRender(); });
  ["scFrom", "scTo", "scAll"].forEach((id) => $(id).addEventListener("change", scRender));
  document.querySelector("main").addEventListener("change", scOnChange);
  $("scTblList").addEventListener("click", (e) => { const i = e.target.dataset.tbDel; if (i == null) return; SC.tables.splice(+i, 1); store.set(SC_TBL_LS, SC.tables); scRender(); });
  $("btnScDl").addEventListener("click", () => { download(new Blob([scXlsx()]), `거래명세서_대조_${fmtDate(new Date()).slice(5).replace("-", "")}.xlsx`); toast("대조 결과 엑셀을 받았습니다"); });
  $("btnScMail").addEventListener("click", () => {
    const ms = scMails(); if (!ms.length) return toast("확인 메일을 쓸 차이가 없습니다");
    for (const m of ms) download(scEml(m.subject, m.body), safeName(`${m.subject}_${m.vendor}`) + ".eml");
    $("scMailPrev").innerHTML = ms.map((m) => `<div class="box"><b>${esc(m.vendor)}</b> · ${esc(m.subject)}<pre style="white-space:pre-wrap;margin:6px 0 0">${esc(m.body)}</pre></div>`).join("");
    toast(`확인 메일 초안 ${ms.length}통을 받았습니다. 더블클릭해 Outlook에서 받는 사람을 넣고 보내세요(자동 발송 없음)`);
  });
  scRender();
}
