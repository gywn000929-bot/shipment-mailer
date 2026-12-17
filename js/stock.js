/* 재고 리스트 만들기 (stock.html)
   ERP 출고(대기) 엑셀 → 품목명별 출고수량 합계 → 「연호 재고리스트」와 같은 양식 엑셀.
   양식: A1 제목(업체·에어 등) B1 (YY-MM-DD) / 2행 품목명△ | 출고수량 | 팔레트 | 수량 ×3 / 품목명 오름차순 / 맨 끝 「합 계」 SUBTOTAL.
   팔레트·수량 칸은 비워 둔다(인쇄해서 손으로 적는 칸). */
"use strict";
const SK = { files: [], rows: [], edits: {}, off: { date: new Set(), fac: new Set(), pal: new Set(), cust: new Set() } };

const COLS = {
  name: ["품목명△", "품목명", "ITEMNM", "PARTNAME", "ITEMNAME"],
  qty: ["출고수량", "입고수량", "미납수량", "수량", "QTY", "Q'TY", "SHIPPEDQ'TY"],
  date: ["출고일자", "입고일자", "납기일자", "일자"],
  pal: ["PALLETNO", "파렛트", "팔레트"],
  cust: ["출고처명", "거래처명", "수주처"],
  ord: ["수주번호", "고객주문번호"],
};
const hk = (s) => clean(s).replace(/\s+/g, "").toUpperCase();
const findCol = (hd, keys) => { for (const k of keys) { const i = hd.findIndex((h) => hk(h) === hk(k)); if (i >= 0) return i; } return -1; };
const skName = (v) => clean(String(v == null ? "" : v).replace(/\u00a0/g, " "));
const dKey = (v) => {
  const m = clean(v).match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/); if (m) return `${m[1]}-${pad2(+m[2])}-${pad2(+m[3])}`;
  const d = toDate(v); return d ? fmtDate(d) : "";
};
const facOf = (s) => { const m = clean(s).toUpperCase().match(/^F(\d)/); return m ? "F" + m[1] : ""; };
// 엑셀(ERP) 오름차순과 같게: 대문자 기준 코드 순
const cmp = (a, b) => { const x = a.toUpperCase(), y = b.toUpperCase(); return x < y ? -1 : x > y ? 1 : 0; };

function readSheet(rows, file, sheet) {
  for (let h = 0; h < Math.min(rows.length, 15); h++) {
    const hd = (rows[h] || []).map((x) => (x == null ? "" : String(x)));
    const c = Object.fromEntries(Object.entries(COLS).map(([k, keys]) => [k, findCol(hd, keys)]));
    if (c.name < 0 || c.qty < 0) continue;
    const out = [];
    for (let r = h + 1; r < rows.length; r++) {
      const row = rows[r] || [], name = skName(row[c.name]), qty = toNum(row[c.qty]);
      if (!name || !qty || /^합\s*계$|^소\s*계$|TOTAL/i.test(name)) continue;
      out.push({
        name, qty, file, date: c.date >= 0 ? dKey(row[c.date]) : "",
        pal: c.pal >= 0 ? clean(row[c.pal]) : "", cust: c.cust >= 0 ? clean(row[c.cust]) : "",
        fac: c.ord >= 0 ? facOf(row[c.ord]) : "",
      });
    }
    return { out, qtyCol: hd[c.qty] };
  }
  return null;
}

async function skLoad(files) {
  for (const f of files) {
    try {
      const wb = XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true });
      let got = null;
      for (const sn of wb.SheetNames) { got = readSheet(sheetRows(wb, sn), f.name, sn); if (got && got.out.length) break; }
      if (!got || !got.out.length) { SK.files.push({ name: f.name, bad: "품목명 · 수량 열을 찾지 못함" }); continue; }
      SK.files = SK.files.filter((x) => x.name !== f.name); SK.rows = SK.rows.filter((x) => x.file !== f.name);
      SK.files.push({ name: f.name, n: got.out.length, col: got.qtyCol }); SK.rows.push(...got.out);
    } catch (e) { SK.files.push({ name: f.name, bad: "열 수 없음 (엑셀에서 .xlsx로 저장해 넣어 보세요)" }); }
  }
  // 처음 넣을 때: 날짜는 가장 늦은 날 하나만 켜 둔다 (보통 다음 선적일)
  const dates = uniq(SK.rows.map((r) => r.date).filter(Boolean)).sort();
  if (dates.length > 1) { SK.off.date = new Set(dates.slice(0, -1)); }
  if (dates.length) $("skDate").value = dates[dates.length - 1];
  SK.edits = {};
  renderFilters(); renderStock();
}

function facet(key, label, fmtv) {
  const cnt = {}; for (const r of SK.rows) if (r[key]) cnt[r[key]] = (cnt[r[key]] || 0) + 1;
  const vals = Object.keys(cnt).sort(); if (vals.length < 2) return "";
  const box = vals.map((v) => `<label class="chk"><input type="checkbox" data-f="${key}" value="${esc(v)}" ${SK.off[key].has(v) ? "" : "checked"}>${esc(fmtv ? fmtv(v) : v)} <span class="muted">(${cnt[v]}줄)</span></label>`).join("");
  const btn = `<button class="sm" data-all="${key}">전체</button> <button class="sm" data-none="${key}">해제</button>`;
  if (vals.length > 15) {   // 파렛트 번호처럼 많으면 접어 둔다
    const offN = vals.filter((v) => SK.off[key].has(v)).length;
    return `<details class="flt"${offN ? " open" : ""}><summary><b>${label}</b> ${vals.length}개 — ${offN ? `${offN}개 뺌` : "전부 사용"} (눌러서 고르기)</summary>${btn}<br>${box}</details>`;
  }
  return `<div class="flt"><b>${label}</b> ${btn}<br>${box}</div>`;
}
function renderFilters() {
  const src = SK.files.map((f) => f.bad ? `<span class="warn">✗ ${esc(f.name)} — ${f.bad}</span>` : `✓ ${esc(f.name)} — ${f.n}줄 (${esc(f.col)})`).join("<br>");
  $("skSrc").innerHTML = src;
  const wd = (v) => { const d = parseISO(v); return `${d.getMonth() + 1}/${d.getDate()}(${weekdayKo(d)})`; };
  const html = facet("date", "출고일자", wd) + facet("fac", "공장") + facet("cust", "거래처") + facet("pal", "PALLET No");
  $("skFilters").innerHTML = html || (SK.rows.length ? "고를 것이 없습니다 (모든 줄 사용)." : "파일을 넣으면 출고일자 · 공장 · 파렛트 · 거래처 목록이 나옵니다.");
}

function pasted() {
  const out = [];
  for (const line of $("skPaste").value.split(/\r?\n/)) {
    if (!line.trim()) continue;
    let p = line.split("\t");
    if (p.length < 2) { const m = line.trim().match(/^(.*\S)\s+([\d,]+(?:\.\d+)?)$/); p = m ? [m[1], m[2]] : [line]; }
    const qi = p.findIndex((x, i) => i > 0 && toNum(x)); if (qi < 0) continue;
    const name = skName(p[0]); if (name) out.push({ name, qty: toNum(p[qi]) });
  }
  return out;
}
function listRows() {
  const m = new Map();
  for (const r of SK.rows) {
    if (["date", "fac", "cust", "pal"].some((k) => r[k] && SK.off[k].has(r[k]))) continue;
    const x = m.get(r.name) || { name: r.name, erp: 0, add: 0 }; x.erp += r.qty; m.set(r.name, x);
  }
  for (const p of pasted()) { const x = m.get(p.name) || { name: p.name, erp: 0, add: 0 }; x.add += p.qty; m.set(p.name, x); }
  return [...m.values()].map((x) => ({ ...x, qty: SK.edits[x.name] != null ? SK.edits[x.name] : x.erp + x.add })).sort((a, b) => cmp(a.name, b.name));
}
function renderStock() {
  const L = listRows(), on = L.filter((x) => x.qty > 0), tot = on.reduce((a, x) => a + x.qty, 0);
  $("skSum").innerHTML = SK.rows.length || L.length ? `<b>${on.length}</b>품목 · 합계 <b>${fmtNum(tot)}</b>` + (L.some((x) => x.add) ? ` · 붙여 넣은 품목 ${L.filter((x) => x.add).length}개` : "") : "아직 없음";
  $("skTbl").innerHTML = `<tr><th>품목명△</th><th class="n">출고수량</th><th class="n">ERP</th><th class="n">붙여넣기</th></tr>`
    + L.map((x) => `<tr class="${x.add ? "add" : ""}"><td>${esc(x.name)}</td><td class="n"><input class="q" data-n="${esc(x.name)}" value="${x.qty}"></td><td class="n">${x.erp ? fmtNum(x.erp) : ""}</td><td class="n">${x.add ? fmtNum(x.add) : ""}</td></tr>`).join("")
    + (L.length ? `<tr class="tot"><td>합 계</td><td class="n">${fmtNum(tot)}</td><td></td><td></td></tr>` : "");
}

// ---------------------------------------------------------------- 엑셀 (연호 재고리스트 양식)
function skStamp() { const v = $("skDate").value; if (!v) return ""; const [y, m, d] = v.split("-"); return `(${y.slice(2)}-${m}-${d})`; }
function skWorkbook() {
  const L = listRows().filter((x) => x.qty > 0);
  const thin = { style: "thin", color: { rgb: "000000" } }, B = { top: thin, bottom: thin, left: thin, right: thin };
  const F = (sz, b) => ({ name: "맑은 고딕", sz, bold: !!b });
  const ws = {}, put = (r, c, cell) => { ws[XLSX.utils.encode_cell({ r, c })] = cell; };
  put(0, 0, { t: "s", v: $("skTitle").value.trim() || "재고", s: { font: F(16, 1) } });
  put(0, 1, { t: "s", v: skStamp(), s: { font: F(16, 1) } });
  ["품목명△", "출고수량", "팔레트", "수량", "팔레트", "수량", "팔레트", "수량"].forEach((h, c) => put(1, c, { t: "s", v: h, s: { font: F(14, 1), border: B, alignment: { horizontal: "center", vertical: "center" } } }));
  const num = { font: F(14), border: B, alignment: { horizontal: "right", vertical: "center" }, numFmt: "#,##0" };
  L.forEach((x, i) => {
    const r = i + 2;
    put(r, 0, { t: "s", v: x.name, s: { font: F(14), border: B, alignment: { horizontal: "left", vertical: "center" } } });
    put(r, 1, { t: "n", v: x.qty, s: num });
    for (let c = 2; c < 8; c++) put(r, c, { t: "s", v: "", s: num });
  });
  const tr = L.length + 2, tot = L.reduce((a, x) => a + x.qty, 0);
  put(tr, 0, { t: "s", v: "합 계", s: { font: F(14, 1), border: B, alignment: { horizontal: "center", vertical: "center" } } });
  put(tr, 1, { t: "n", v: tot, f: `SUBTOTAL(9,B3:B${tr})`, s: { ...num, font: F(14, 1) } });
  for (let c = 2; c < 8; c++) put(tr, c, { t: "s", v: "", s: num });
  ws["!ref"] = `A1:H${tr + 1}`;
  ws["!cols"] = [40, 15.6, 11.6, 13, 11.6, 13, 11.6, 13].map((wch) => ({ wch }));
  ws["!rows"] = Array.from({ length: tr + 1 }, () => ({ hpt: 27.95 }));
  ws["!margins"] = { left: 0.75, right: 0.75, top: 1, bottom: 1, header: 0.5, footer: 0.5 };
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "재고 리스트");
  wb.Workbook = { Names: [{ Name: "_xlnm.Print_Titles", Sheet: 0, Ref: "'재고 리스트'!$2:$2" }] };
  return { wb, n: L.length };
}
function skFileName() { const v = $("skDate").value.replace(/-/g, ""); return safeName(`${$("skTitle").value.trim() || "재고"}_재고리스트_${v ? v.slice(4) : ""}.xlsx`); }
async function skDownload() {
  const { wb, n } = skWorkbook(); if (!n) { toast("넣을 품목이 없습니다"); return; }
  let u8 = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  // 인쇄: 가로 1쪽에 맞춤, 세로 방향 (xlsx-js-style이 pageSetup을 안 써서 시트 XML에 직접 넣음)
  try {
    const zip = await window.JSZip?.loadAsync?.(u8);
    if (zip) {
      const p = "xl/worksheets/sheet1.xml"; let x = await zip.file(p).async("string");
      x = x.replace(/<sheetPr[^>]*\/>|<sheetPr>.*?<\/sheetPr>/, "").replace(/(<worksheet[^>]*>)/, '$1<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
      x = x.replace(/<pageSetup[^>]*\/>/, "").replace(/(<pageMargins[^>]*\/>)/, '$1<pageSetup orientation="portrait" fitToWidth="1" fitToHeight="0"/>');
      zip.file(p, x); u8 = await zip.generateAsync({ type: "uint8array" });
    }
  } catch (e) { /* 인쇄 설정 없이 받기 */ }
  download(new Blob([u8], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), skFileName());
  toast(`${n}품목 엑셀을 받았습니다`);
}

function initStock() {
  $("skDate").value = fmtDate(new Date());
  const drop = $("skDrop"), inp = $("skFiles");
  drop.addEventListener("click", () => inp.click());
  drop.addEventListener("dragover", (e) => { e.preventDefault(); drop.classList.add("over"); });
  drop.addEventListener("dragleave", () => drop.classList.remove("over"));
  drop.addEventListener("drop", (e) => { e.preventDefault(); drop.classList.remove("over"); skLoad([...e.dataTransfer.files]); });
  inp.addEventListener("change", () => { skLoad([...inp.files]); inp.value = ""; });
  $("skFilters").addEventListener("change", (e) => {
    const t = e.target; if (!t.dataset.f) return;
    const s = SK.off[t.dataset.f]; t.checked ? s.delete(t.value) : s.add(t.value);
    if (t.dataset.f === "date") { const on = [...$("skFilters").querySelectorAll('input[data-f="date"]:checked')].map((i) => i.value).sort(); if (on.length) $("skDate").value = on[on.length - 1]; }
    SK.edits = {}; renderStock();
  });
  $("skFilters").addEventListener("click", (e) => {
    const k = e.target.dataset.all || e.target.dataset.none; if (!k) return;
    SK.off[k] = e.target.dataset.all ? new Set() : new Set(SK.rows.map((r) => r[k]).filter(Boolean));
    SK.edits = {}; renderFilters(); renderStock();
  });
  $("skPaste").addEventListener("input", renderStock);
  $("skTbl").addEventListener("change", (e) => { const n = e.target.dataset.n; if (n == null) return; SK.edits[n] = toNum(e.target.value) || 0; renderStock(); });
  $("btnSkReset").addEventListener("click", () => { SK.edits = {}; renderStock(); });
  $("btnSkDl").addEventListener("click", skDownload);
  $("btnSkCopy").addEventListener("click", () => {
    const L = listRows().filter((x) => x.qty > 0);
    navigator.clipboard.writeText(L.map((x) => `${x.name}\t${x.qty}`).join("\n")).then(() => toast(`${L.length}줄 복사했습니다`));
  });
  renderStock();
}
