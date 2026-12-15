/* KET RPA 출하내역 반영(ket.html 3번 칸) · 출하내역 ↔ 입고 대조(ket-check.html)
   - 출하내역: rpa1@ket.com 이 매일 보내는 "대아홀딩스 주식회사_YYYYMMDD.xlsx"
     열: 판매처명 | 납품번호 | 자재번호 | PO번호("태국1(12/09~12/30)") | 출고일("2026.12.15") | 수량 | 단가 | 금액 | 납기요청일
   - 입고 파일: 전산 입고 엑셀("KET 0824 입고.xls")
     열: … 품목명△(MG610455T-002) | 입고일자 | 입고수량 | … | 거래처명(한국단자공업(주)) | 거래처 품목코드(610455T-002) | … | 발주번호 …
   - 품번 비교: 대문자, "(K)"·"(REV 1)"·뒤 색상(" RED") 무시, 앞 영문 접두(MG·ST 등) 무시
     예) "MG685432 RED" = "685432", "ST731325-N(REV 1)" = "731325-N"
   - 파일은 브라우저 밖으로 나가지 않는다 */
"use strict";
const RPA = { ship: [], shipFiles: [], inb: null, rpaIn: null };   // 3번 칸 출하내역, 4번 칸 입고·출하
const RPA_DONE_LS = "ket_rpa_done_v1";   // 대기수량에 이미 뺀 출하 줄(같은 파일 두 번 빼지 않게)

const pk = (v) => {
  let s = clean(v).toUpperCase();
  s = s.replace(/\((K|KET)\)/g, " ").replace(/\(\s*REV[^)]*\)/g, " ").trim();
  s = s.split(/\s+/)[0] || "";
  s = s.replace(/^[A-Z]{1,3}(?=\d)/, "");
  return s.replace(/[^0-9A-Z\-]/g, "");
};
const ymd = (v) => {
  if (v instanceof Date && !isNaN(v)) { const d = dayOf(v); return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`; }
  if (typeof v === "number" && v > 30000 && v < 80000) { const d = new Date(Math.round((v - 25569) * 86400000)); return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())}`; }
  const m = clean(v).match(/(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})/);
  if (m) return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
  const d = toDate(v); return d ? fmtDate(d) : clean(v);
};
const md = (s) => (/^\d{4}-\d\d-\d\d$/.test(s) ? `${+s.slice(5, 7)}/${+s.slice(8)}` : s);
const fmtN = (n) => (n == null || n === "" ? "" : Number(n).toLocaleString());
const todayYmd = () => fmtDate(new Date());

// ---------------------------------------------------------------- 표 읽기(머리글 찾기)
const COLS = {
  key: ["자재번호", "거래처품목코드", "수주처품목코드", "품번", "PARTNO", "품목코드", "품목명△", "품목명", "ITEMCD", "ITEMNM"],
  qty: ["수량", "입고수량", "출고수량", "납품수량", "QTY"],
  date: ["출고일", "입고일자", "입고일", "납품일", "일자", "DATE"],
  dlv: ["납품번호", "입고번호"],
  po: ["PO번호", "발주번호", "수주번호"],
  vendor: ["거래처명", "판매처명"],
  name: ["품목명△", "품목명"],
};
const hn = (v) => clean(v).replace(/\s+/g, "").toUpperCase();
function guessCols(h) {   // h: 머리글 줄(정리된 값). 같은 칸을 두 번 쓰지 않는다
  const used = new Set(), pick = (names) => { for (const n of names) { const k = h.findIndex((c, i) => !used.has(i) && c === hn(n)); if (k >= 0) { used.add(k); return k; } } return -1; };
  const c = {};
  c.key = pick(COLS.key); c.qty = pick(COLS.qty); c.date = pick(COLS.date); c.dlv = pick(COLS.dlv); c.po = pick(COLS.po); c.vendor = pick(COLS.vendor);
  c.name = h.findIndex((x, i) => i !== c.key && COLS.name.map(hn).includes(x));
  return c;
}
function readTable(rows) {   // 머리글 줄과 자동으로 고른 칸
  for (let i = 0; i < Math.min(20, rows.length); i++) {
    const h = (rows[i] || []).map(hn);
    const c = guessCols(h);
    if (c.key >= 0 && c.qty >= 0) return { hi: i, head: (rows[i] || []).map((x) => clean(x)), cols: c };
  }
  return null;
}
async function readBook(file) {
  const wb = XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: true });
  const out = [];
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn), t = readTable(rows);
    if (t) out.push({ file: file.name, sheet: sn, rows, ...t });
  }
  // 한 파일에 표가 여러 장이면(전산 입고 파일의 Sheet2 요약 등) 칸이 가장 많은 표 하나만 쓴다
  return out.length > 1 ? [out.reduce((a, b) => (b.head.filter(Boolean).length > a.head.filter(Boolean).length ? b : a))] : out;
}
function tableRows(t) {   // 현재 칸 선택으로 줄 만들기. 합계 줄·빈 줄은 뺀다
  const c = t.cols, out = [];
  for (let r = t.hi + 1; r < t.rows.length; r++) {
    const row = t.rows[r] || [], code = clean(row[c.key]), qty = toNum(row[c.qty]);
    if (!code || /^(합계|계|소계|총계|TOTAL|SUM)$/i.test(code.replace(/\s/g, ""))) continue;
    if (c.name >= 0 && /^(합계|계|소계)$/.test(clean(row[c.name]))) continue;
    out.push({
      code, key: pk(code), qty, date: c.date >= 0 ? ymd(row[c.date]) : "", dlv: c.dlv >= 0 ? clean(row[c.dlv]) : "", po: c.po >= 0 ? clean(row[c.po]) : "",
      vendor: c.vendor >= 0 ? clean(row[c.vendor]) : "", name: c.name >= 0 ? clean(row[c.name]) : "", file: t.file,
    });
  }
  return out;
}
const isKetVendor = (v) => /한국단자|KET/i.test(v);
const facOfPo = (po) => (/태국\s*5|F5/i.test(po) ? "F5" : /태국\s*[12]|F[12]/i.test(po) ? "F1·F2" : "");

// ---------------------------------------------------------------- 3. 출하내역 → 대기수량
async function rpaAddShip(files) {
  const got = [];
  for (const f of files) {
    try { const ts = await readBook(f); if (!ts.length) toast(`${f.name}: 자재번호·수량 칸을 찾지 못했습니다`); got.push(...ts); }
    catch (e) { console.error(e); toast(`${f.name}: 읽지 못했습니다 (${e.message || e})`); }
  }
  for (const t of got) {
    if (RPA.shipFiles.some((x) => x.file === t.file && x.sheet === t.sheet)) continue;
    RPA.shipFiles.push(t); RPA.ship.push(...tableRows(t));
  }
  renderShip();
}
const shipId = (s) => [s.dlv, s.code, s.po, s.date, s.qty].join("|");
function matchShip() {   // 출하 줄마다 KET 대기 표의 줄을 찾는다
  const items = (typeof KET !== "undefined" ? KET.items : []) || [], done = new Set(store.get(RPA_DONE_LS, []));
  const byKey = new Map();
  items.forEach((it, i) => { const k = pk(it.nm); if (!byKey.has(k)) byKey.set(k, []); byKey.get(k).push(i); });
  return RPA.ship.map((s) => {
    let cand = byKey.get(s.key) || [];
    const fac = facOfPo(s.po);
    if (cand.length > 1 && fac) { const f = cand.filter((i) => items[i].fac === fac); if (f.length) cand = f; }
    if (cand.length > 1) { const f = cand.filter((i) => items[i].wait > 0); if (f.length) cand = f; }
    const i = cand.length ? cand[0] : -1;
    return { ...s, idx: i, item: i >= 0 ? items[i] : null, many: cand.length > 1, done: done.has(shipId(s)) };
  });
}
function shipView() {   // 품목 줄마다: 대기 → 이번 출하 → 남는 잔량
  const m = matchShip(), per = new Map();
  for (const s of m) if (s.idx >= 0 && !s.done) per.set(s.idx, (per.get(s.idx) || 0) + s.qty);
  return m.map((s) => {
    if (s.idx < 0) return { ...s, st: "미매칭", left: null };
    const left = s.item.wait - (s.done ? 0 : per.get(s.idx));
    return { ...s, left, st: s.done ? "이미 반영" : left < 0 ? "대기보다 많이 출하" : "매칭" };
  });
}
function renderShip() {
  const el = $("rpaShipOut"), sum = $("rpaShipSum");
  if (!RPA.ship.length) { el.innerHTML = ""; sum.innerHTML = "출하내역 파일을 넣으면 여기 나옵니다."; $("rpaShipBtns").style.display = "none"; return; }
  const v = shipView(), noKet = !(typeof KET !== "undefined" && KET.items.length);
  const dates = uniq(v.map((x) => x.date).filter(Boolean)).sort(), last = dates[dates.length - 1] || "";
  const today = todayYmd(), dayRows = v.filter((x) => x.date === (dates.includes(today) ? today : last));
  const miss = v.filter((x) => x.st === "미매칭"), over = v.filter((x) => x.st === "대기보다 많이 출하"), ok = v.filter((x) => x.st === "매칭");
  sum.innerHTML = `출하 <b>${v.length}</b>줄 · 수량 <b>${fmtN(v.reduce((a, x) => a + x.qty, 0))}</b> (${dates.map(md).join(", ") || "출고일 없음"})`
    + ` · 매칭 <b>${ok.length}</b> · <span class="${miss.length ? "warn" : ""}">미매칭 <b>${miss.length}</b></span> · <span class="${over.length ? "warn" : ""}">대기보다 많이 출하 <b>${over.length}</b></span>`
    + (v.some((x) => x.done) ? ` · 이미 반영 <b>${v.filter((x) => x.done).length}</b>` : "")
    + (noKet ? `<div class="hint warn">위 1번 칸에 KET 대기 목록이 아직 없어 잔량 계산 없이 출하내역만 보여 줍니다.</div>` : "")
    + `<div class="hint">오늘 입고 예정(출고일 ${md(dates.includes(today) ? today : last)}): <b>${dayRows.length}</b>줄 · ${fmtN(dayRows.reduce((a, x) => a + x.qty, 0))}개</div>`;
  const tr = (x) => {
    const cls = x.st === "미매칭" || x.st === "대기보다 많이 출하" ? "neg" : x.done ? "gone" : "";
    return `<tr class="${cls}"><td>${esc(md(x.date))}</td><td>${esc(x.dlv)}</td><td>${esc(x.code)}</td><td>${esc(x.po)}</td><td class="n">${fmtN(x.qty)}</td>`
      + `<td>${x.item ? esc(x.item.nm) + (x.item.fac ? ` <span class="tag">${esc(x.item.fac)}</span>` : "") + (x.many ? ' <span class="tag no">같은 품번 여러 줄</span>' : "") : ""}</td>`
      + `<td class="n">${x.item ? fmtN(x.item.wait) : ""}</td><td class="n">${x.left == null ? "" : `<b>${fmtN(x.left)}</b>`}</td><td>${esc(x.st)}</td></tr>`;
  };
  el.innerHTML = `<table class="grid"><tr><th>출고일</th><th>납품번호</th><th>자재번호</th><th>PO번호</th><th>출하수량</th><th>대기 표 품목</th><th>지금 대기</th><th>빼면 남는 잔량</th><th>상태</th></tr>`
    + [...miss, ...over, ...v.filter((x) => x.st !== "미매칭" && x.st !== "대기보다 많이 출하")].map(tr).join("") + `</table>`;
  $("rpaShipBtns").style.display = "";
  $("btnRpaApply").disabled = noKet || !v.some((x) => x.idx >= 0 && !x.done);
}
function applyShip() {
  const v = shipView().filter((x) => x.idx >= 0 && !x.done);
  if (!v.length) { toast("뺄 줄이 없습니다"); return; }
  if (!confirm(`매칭된 출하 ${v.length}줄(${fmtN(v.reduce((a, x) => a + x.qty, 0))}개)을 KET 대기수량에서 뺄까요?\n같은 출하 줄은 다시 빼지 않습니다.`)) return;
  const done = store.get(RPA_DONE_LS, []);
  for (const x of v) { const it = KET.items[x.idx]; it.prev = it.prev == null ? it.wait : it.prev; it.wait -= x.qty; done.push(shipId(x)); }
  store.set(RPA_DONE_LS, done.slice(-3000)); saveKet(); renderKet(); renderShip();
  toast(`${v.length}줄을 대기수량에서 뺐습니다. 노란 줄(파렛트 합계와 차이)을 확인하세요`);
}

// ---------------------------------------------------------------- 4. 출하내역 ↔ 입고 파일 대조
async function rpaLoadCmp(which, files) {
  const ts = [];
  for (const f of files) {
    try { const r = await readBook(f); if (!r.length) toast(`${f.name}: 품번·수량 칸을 찾지 못했습니다`); ts.push(...r); }
    catch (e) { console.error(e); toast(`${f.name}: 읽지 못했습니다 (${e.message || e})`); }
  }
  RPA[which] = ts.length ? ts : null;
  renderCmpCols(); renderCmp();
}
function colSel(which, ti, field, label, t) {
  const opts = [`<option value="-1">(없음)</option>`].concat(t.head.map((h, k) => `<option value="${k}"${t.cols[field] === k ? " selected" : ""}>${esc(h || `${k + 1}번째 칸`)}</option>`));
  return `<label>${label} <select data-w="${which}" data-t="${ti}" data-f="${field}">${opts.join("")}</select></label>`;
}
function renderCmpCols() {
  const box = (which, title) => (RPA[which] || []).map((t, ti) => `<div class="row"><b>${esc(title)}</b> ${esc(t.file)}${t.sheet ? ` · ${esc(t.sheet)}` : ""} &nbsp; `
    + colSel(which, ti, "key", "품번 칸", t) + colSel(which, ti, "qty", "수량 칸", t) + colSel(which, ti, "date", "날짜 칸", t) + (which === "inb" ? colSel(which, ti, "vendor", "거래처 칸", t) : "") + `</div>`).join("");
  const h = box("rpaIn", "출하내역") + box("inb", "입고 파일");
  $("cmpCols").innerHTML = h ? `<div class="hint">칸을 자동으로 골랐습니다. 틀리면 여기서 바꾸세요.</div>${h}` : "";
}
function cmpData() {
  const ship = (RPA.rpaIn || []).flatMap(tableRows);
  let inb = (RPA.inb || []).flatMap(tableRows);
  const onlyKet = $("cmpOnlyKet").checked && inb.some((x) => isKetVendor(x.vendor));
  if (onlyKet) inb = inb.filter((x) => !x.vendor || isKetVendor(x.vendor));
  const m = new Map(), get = (k) => { if (!m.has(k)) m.set(k, { key: k, codes: new Set(), names: new Set(), s: 0, i: 0, sd: new Set(), id: new Set(), sn: 0, inN: 0, dlv: new Set() }); return m.get(k); };
  for (const x of ship) { const g = get(x.key); g.s += x.qty; g.sn++; g.codes.add(x.code); if (x.date) g.sd.add(x.date); if (x.dlv) g.dlv.add(x.dlv); }
  for (const x of inb) { const g = get(x.key); g.i += x.qty; g.inN++; g.names.add(x.name || x.code); if (x.code !== x.name) g.codes.add(x.code); if (x.date) g.id.add(x.date); }
  const rows = [...m.values()].map((g) => {
    const d = g.i - g.s;
    const st = !g.sn ? "입고만 있음" : !g.inN ? "입고 누락" : d === 0 ? "일치" : d < 0 ? "입고 적음" : "입고 많음";
    return { ...g, d, st, code: [...g.codes][0] || g.key, name: [...g.names].join(", "), sdt: [...g.sd].sort().map(md).join(", "), idt: [...g.id].sort().map(md).join(", "), dlvs: [...g.dlv].join(", ") };
  });
  const order = { "입고 누락": 0, "입고 적음": 1, "입고 많음": 2, "입고만 있음": 3, "일치": 4 };
  rows.sort((a, b) => order[a.st] - order[b.st] || a.key.localeCompare(b.key));
  return { rows, ship, inb, onlyKet };
}
function renderCmp() {
  const el = $("cmpOut"), sum = $("cmpSum");
  if (!RPA.rpaIn || !RPA.inb) { el.innerHTML = ""; sum.innerHTML = !RPA.rpaIn && !RPA.inb ? "두 파일을 모두 넣으면 바로 대조합니다." : `${RPA.rpaIn ? "입고 파일" : "출하내역(ket대아홀딩스) 파일"}을 넣어 주세요.`; $("cmpBtns").style.display = "none"; return; }
  const { rows, ship, inb, onlyKet } = cmpData(), bad = rows.filter((r) => r.st !== "일치");
  const cnt = (s) => rows.filter((r) => r.st === s).length;
  sum.innerHTML = `품번 <b>${rows.length}</b>개 · 출하 합계 <b>${fmtN(ship.reduce((a, x) => a + x.qty, 0))}</b> · 입고 합계 <b>${fmtN(inb.reduce((a, x) => a + x.qty, 0))}</b>`
    + ` · 일치 <b>${cnt("일치")}</b> · <span class="${bad.length ? "warn" : ""}">안 맞음 <b>${bad.length}</b></span>`
    + ` (입고 누락 ${cnt("입고 누락")} · 입고 적음 ${cnt("입고 적음")} · 입고 많음 ${cnt("입고 많음")} · 입고만 있음 ${cnt("입고만 있음")})`
    + (onlyKet ? `<div class="hint">입고 파일에서 한국단자 줄만 봤습니다.</div>` : "");
  const show = $("cmpAll").checked ? rows : bad;
  el.innerHTML = show.length ? `<table class="grid"><tr><th>품번</th><th>입고 품목명</th><th>출하일</th><th>출하수량</th><th>입고일</th><th>입고수량</th><th>차이(입고−출하)</th><th>상태</th></tr>`
    + show.map((r) => `<tr class="${r.st === "일치" ? "" : r.st === "입고만 있음" || r.st === "입고 많음" ? "dif" : "neg"}"><td>${esc(r.code)}</td><td>${esc(r.name)}</td><td>${esc(r.sdt)}</td><td class="n">${r.sn ? fmtN(r.s) : ""}</td>`
      + `<td>${esc(r.idt)}</td><td class="n">${r.inN ? fmtN(r.i) : ""}</td><td class="n"><b>${r.d ? fmtN(r.d) : "0"}</b></td><td>${esc(r.st)}</td></tr>`).join("") + `</table>`
    : `<div class="box">안 맞는 품번이 없습니다. 모두 일치합니다.</div>`;
  $("cmpBtns").style.display = "";
}

// ---------------------------------------------------------------- 엑셀
function rpaCell(v, o = {}) {
  const thin = { style: "thin", color: { rgb: "000000" } };
  const c = { v: v == null ? "" : v, t: typeof v === "number" ? "n" : "s", s: { border: { top: thin, bottom: thin, left: thin, right: thin }, font: { name: "맑은 고딕", sz: 10, bold: !!o.b }, alignment: { horizontal: o.al || (typeof v === "number" ? "right" : "left"), vertical: "center" } } };
  if (o.bg) c.s.fill = { patternType: "solid", fgColor: { rgb: o.bg } };
  if (c.t === "n") c.z = "#,##0;[Red]-#,##0;0";
  return c;
}
function rpaSheet(wb, name, hdr, rows, widths) {
  const aoa = [hdr.map((h) => rpaCell(h, { b: true, al: "center", bg: "D9E1F2" }))].concat(rows);
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws["!cols"] = widths.map((w) => ({ wch: w }));
  if (aoa.length > 1) ws["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: aoa.length - 1, c: hdr.length - 1 } }) };
  XLSX.utils.book_append_sheet(wb, ws, name);
}
function shipWorkbook() {
  const v = shipView(), wb = XLSX.utils.book_new(), RED = "FFC7CE";
  const row = (x) => { const bg = x.st === "미매칭" || x.st === "대기보다 많이 출하" ? RED : undefined; return [rpaCell(x.date, { bg }), rpaCell(x.dlv, { bg }), rpaCell(x.code, { bg }), rpaCell(x.po, { bg }), rpaCell(x.qty, { bg }), rpaCell(x.item ? x.item.nm : "", { bg }), rpaCell(x.item ? x.item.fac || "" : "", { bg }), rpaCell(x.item ? x.item.wait : "", { bg }), rpaCell(x.left == null ? "" : x.left, { b: true, bg }), rpaCell(x.st, { bg })]; };
  const hdr = ["출고일", "납품번호", "자재번호", "PO번호", "출하수량", "대기 표 품목", "공장", "지금 대기", "빼면 남는 잔량", "상태"], w = [11, 11, 16, 20, 10, 24, 7, 10, 12, 16];
  rpaSheet(wb, "출하 반영", hdr, v.map(row), w);
  const dates = uniq(v.map((x) => x.date).filter(Boolean)).sort(), today = todayYmd(), day = dates.includes(today) ? today : dates[dates.length - 1];
  rpaSheet(wb, "입고 예정", ["출고일", "납품번호", "자재번호", "품목명", "수량"], v.filter((x) => x.date === day).map((x) => [rpaCell(x.date), rpaCell(x.dlv), rpaCell(x.code), rpaCell(x.item ? x.item.nm : ""), rpaCell(x.qty)]), [11, 11, 16, 24, 10]);
  rpaSheet(wb, "미매칭", hdr, v.filter((x) => x.st === "미매칭" || x.st === "대기보다 많이 출하").map(row), w);
  return wb;
}
function cmpWorkbook() {
  const { rows } = cmpData(), wb = XLSX.utils.book_new();
  const hdr = ["품번", "입고 품목명", "출하일", "납품번호", "출하수량", "입고일", "입고수량", "차이(입고−출하)", "상태"], w = [16, 26, 14, 20, 10, 14, 10, 14, 12];
  const row = (r) => { const bg = r.st === "일치" ? undefined : r.st === "입고만 있음" || r.st === "입고 많음" ? "FFF2CC" : "FFC7CE"; return [rpaCell(r.code, { bg }), rpaCell(r.name, { bg }), rpaCell(r.sdt, { bg }), rpaCell(r.dlvs, { bg }), rpaCell(r.sn ? r.s : "", { bg }), rpaCell(r.idt, { bg }), rpaCell(r.inN ? r.i : "", { bg }), rpaCell(r.d, { b: true, bg }), rpaCell(r.st, { bg })]; };
  rpaSheet(wb, "안 맞는 내역", hdr, rows.filter((r) => r.st !== "일치").map(row), w);
  rpaSheet(wb, "전체 대조", hdr, rows.map(row), w);
  return wb;
}
const mmdd = () => { const d = new Date(); return `${pad2(d.getMonth() + 1)}${pad2(d.getDate())}`; };

// ---------------------------------------------------------------- 묶기
function initKetRpa() {   // 있는 칸만 묶는다: ket.html(3번 출하 반영), ket-check.html(출하 ↔ 입고 대조)
  if ($("dropRpa")) {
    bindDrop("dropRpa", "rpaFiles", "rpaName");
    $("rpaFiles").addEventListener("change", () => { rpaAddShip([...$("rpaFiles").files]); $("rpaFiles").value = ""; });
    $("btnRpaApply").onclick = applyShip;
    $("btnRpaDl").onclick = () => download(new Blob([XLSX.write(shipWorkbook(), { type: "array", bookType: "xlsx" })]), `KET 출하내역 반영_${mmdd()}.xlsx`);
    $("btnRpaClear").onclick = () => { RPA.ship = []; RPA.shipFiles = []; $("rpaName").textContent = "아직 없음"; $("dropRpa").classList.remove("has"); renderShip(); };
    renderShip();
  }
  if ($("dropCmpShip")) {
    bindDrop("dropCmpShip", "cmpShipFiles", "cmpShipName");
    bindDrop("dropCmpIn", "cmpInFiles", "cmpInName");
    $("cmpShipFiles").addEventListener("change", () => rpaLoadCmp("rpaIn", [...$("cmpShipFiles").files]));
    $("cmpInFiles").addEventListener("change", () => rpaLoadCmp("inb", [...$("cmpInFiles").files]));
    $("cmpCols").addEventListener("change", (e) => { const s = e.target; if (!s.dataset.f) return; RPA[s.dataset.w][+s.dataset.t].cols[s.dataset.f] = +s.value; renderCmp(); });
    $("cmpAll").addEventListener("change", renderCmp); $("cmpOnlyKet").addEventListener("change", renderCmp);
    $("btnCmpDl").onclick = () => download(new Blob([XLSX.write(cmpWorkbook(), { type: "array", bookType: "xlsx" })]), `KET 출하-입고 대조_${mmdd()}.xlsx`);
    renderCmp();
  }
}
