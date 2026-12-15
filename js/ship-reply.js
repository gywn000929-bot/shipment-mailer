/* ✈ 태국 PO·REQUEST 선적 가능일 회신 (ship-reply.html)
   태국 주문서(NEW PO) · REQUEST AIR/SEA 파일의 품목마다 언제 보낼 수 있는지 계산해서
   "Received. Thanks. / It can be shipped by air ETD 18-Dec." 회신 초안을 만든다.
   - 재고: 주간 리스트(선박 및 에어리스트 엑셀)의 STOCK / BALANCE 1. 없으면 준비 기간만으로 계산.
   - 에어: 화요일(월요일 반장님 리스트 기준)·금요일(수요일 REMAIN 기준) — air-confirm과 같은 규칙.
   - 선박: 주간 리스트 ETD 칸 날짜(또는 직접 적은 날짜). 마감은 ETD n일 전.
   - 메일은 보내지 않는다. .eml(X-Unsent) · 복사 · Outlook 임시 보관함 초안(이 PC 메일 작성기 프로그램)까지만.
   모든 계산은 브라우저 안에서 한다. */
"use strict";
const SR = { rows: [], stock: null, vessel: [], mail: null, out: null };
const SR_OPT_KEY = "ship_reply_opts_v1";
const SR_DEF = {
  firstLine: "Received. Thanks.", greet: "", poMode: "auto", transit: 10, vesselCut: 3,
  leadOnOrder: 7, leadNew: 21, makerLead: "", split: true, vesselTxt: "", to: "",
};
const srOpt = () => ({ ...SR_DEF, ...store.get(SR_OPT_KEY, {}) });
const srSetOpt = (k, v) => { const o = store.get(SR_OPT_KEY, {}); o[k] = v; store.set(SR_OPT_KEY, o); };

// ---------------------------------------------------------------- 날짜
const srDay = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate());
const srToday = () => srDay(window.SR_NOW ? new Date(window.SR_NOW) : new Date());   // 시험용: window.SR_NOW
const srEtd = (d) => `${d.getDate()}-${MON[d.getMonth()]}`;   // 회신 문구 "18-Dec"
const srIso = (d) => (d ? fmtDate(d) : "");
/** 날짜 셀 → Date. "18-Dec", "18-Dec-26", "02 December 2026", "2026-12-18", 엑셀 일련번호, Date. 연도가 없으면 오늘에서 가까운 앞날 */
function srDate(v) {
  if (v == null || v === "") return null;
  if (v instanceof Date) return isNaN(v) ? null : srDay(dayOf(v));
  if (typeof v === "number" && v > 30000 && v < 80000) return srDay(new Date(Math.round((v - 25569) * 864e5) + new Date().getTimezoneOffset() * 6e4 + 36e5));
  const s = clean(v);
  let m = s.match(/(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/(\d{1,2})[\s\-./]*([A-Za-z]{3})[A-Za-z]*[\s\-./,]*(\d{2,4})?/);
  if (!m) return null;
  const mi = MON.findIndex((x) => x.toLowerCase() === m[2].toLowerCase()); if (mi < 0) return null;
  if (m[3]) return new Date(m[3].length === 2 ? 2000 + +m[3] : +m[3], mi, +m[1]);
  const t = srToday(); let d = new Date(t.getFullYear(), mi, +m[1]);
  if (d - t < -120 * 864e5) d = new Date(t.getFullYear() + 1, mi, +m[1]);   // 12월에 "5-Jan" → 다음 해
  return d;
}
/** 다음 에어 ETD: 화(마감 월요일 리스트) · 금(마감 수요일 REMAIN). 준비일과 오늘이 마감 이전이어야 한다 */
function srNextAir(ready) {
  const t = srToday(), r = ready > t ? ready : t;
  for (let i = 1; i < 70; i++) {
    const d = addDays(t, i), w = d.getDay(); if (w !== 2 && w !== 5) continue;
    if (addDays(d, w === 2 ? -1 : -2) >= r) return d;
  }
  return null;
}
function srNextVessel(ready, vessel, cut) {
  const t = srToday(), r = ready > t ? ready : t;
  return vessel.find((d) => addDays(d, -cut) >= r) || null;
}

// ---------------------------------------------------------------- 파일 읽기
const srKey = (v) => clean(v).replace(/[\s.'’_\-/()]/g, "").toUpperCase();
const srCd = (v) => clean(v).replace(/\s+/g, "").toUpperCase();
const SR_COLS = {
  cd: ["ITEMCD", "ITEMCODE", "ITEMNO", "PARTNO", "품목코드", "자재번호"],
  name: ["ITEMNM", "PARTNAME", "ITEMNAME", "DESCRIPTION", "품목명"],
  spec: ["ITEMSPEC"], maker: ["MAKER", "MAKERNM"], fac: ["FAC", "FACTORY"],
  qty: ["QTY", "PURCHASEREQUEST", "REQUESTQTY", "REQQTY", "ORDERQTY", "QUANTITY", "QTY"],
  need: ["NEEDETD", "DELIVERYDATE", "REQUIREDDATE", "REQDATE", "SHORTDEL", "ETA"],
  no: ["ORDERNO", "PONO", "PONUMBER"], seq: ["SEQ", "NO"],
  stock: ["STOCK"], bal1: ["BALANCE1"],
};
function srHead(rows) {
  for (let i = 0; i < Math.min(rows.length, 30); i++) {
    const h = (rows[i] || []).map(srKey), col = {};
    for (const [k, names] of Object.entries(SR_COLS)) { const c = names.map((n) => h.indexOf(n)).find((x) => x >= 0); if (c != null) col[k] = c; }   // 앞에 적은 이름 먼저 (NEED ETD > Short Del.)
    const etd = []; h.forEach((x, c) => { if (/^ETD\d/.test(x)) etd.push({ c, d: srDate(clean(rows[i][c]).replace(/^ETD\s*/i, "")) }); });
    if (col.cd != null && (col.qty != null || etd.length || col.stock != null)) return { i, col, etd };
  }
  return null;
}
/** "600>>2,100" → 2100, "500>>0" → 0 */
function srQty(v) { if (typeof v === "number") return v; const s = clean(v).split(/>>|→|->/).pop(); return toNum(s) || 0; }
const srFac = (file, sheet) => ((`${file} ${sheet}`.toUpperCase().match(/F\s*([125])(?!\d)/) || [])[1] ? "F" + `${file} ${sheet}`.toUpperCase().match(/F\s*([125])(?!\d)/)[1] : "");

/** 태국에서 받은 파일 한 개 → 품목 줄들. 주문서(Order No) = PO, 이름·시트에 AIR = AIR, ETD 칸이 있으면 SEA */
function srParseRequest(wb, fileName) {
  const out = [];
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn), h = srHead(rows); if (!h || (h.col.qty == null && !h.etd.length)) continue;
    const c = h.col, g = (r, k) => (c[k] == null ? "" : r[c[k]]);
    const kind = c.no != null ? "PO" : h.etd.length ? "SEA" : /AIR/i.test(fileName + " " + sn) ? "AIR" : /SEA|SHIP|VESSEL/i.test(fileName + " " + sn) ? "SEA" : "REQ";
    for (const r of rows.slice(h.i + 1)) {
      const cd = srCd(g(r, "cd")); if (!cd || /TOTAL|합계/i.test(cd)) continue;
      const base = { src: kind, file: fileName, fac: clean(g(r, "fac")).toUpperCase() || srFac(fileName, sn), no: clean(g(r, "no")), seq: clean(g(r, "seq")),
        cd, maker: clean(g(r, "maker")), name: [clean(g(r, "name")), clean(g(r, "spec"))].filter(Boolean).join(" ") };
      if (h.etd.length && c.no == null) {   // 선박 요청 SUMMARY: ETD 칸마다 한 줄
        for (const e of h.etd) { const q = srQty(r[e.c]); if (q > 0) out.push({ ...base, src: "SEA", qty: q, need: e.d, needTxt: e.d ? srEtd(e.d) : "" }); }
        continue;
      }
      const q = srQty(g(r, "qty")); if (!(q > 0)) continue;
      const nv = g(r, "need"), urgent = /URGENT|ASAP/i.test(clean(nv));
      out.push({ ...base, qty: q, need: urgent ? srToday() : srDate(nv), needTxt: clean(nv instanceof Date ? srEtd(srDay(nv)) : nv), urgent });
    }
    if (out.length) break;   // 첫 번째로 읽히는 시트만 (요약·피벗 시트 중복 방지)
  }
  return out;
}
/** 주간 리스트(선박 및 에어리스트) → 공장·품목별 STOCK / BALANCE 1, 선박 ETD 날짜 */
function srParseList(wb) {
  const map = new Map(), vessel = [];
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn), h = srHead(rows); if (!h || h.col.stock == null) continue;
    h.etd.forEach((e) => { if (e.d && !vessel.some((v) => +v === +e.d)) vessel.push(e.d); });
    for (const r of rows.slice(h.i + 1)) {
      const cd = srCd(r[h.col.cd]); if (!cd) continue;
      const fac = h.col.fac != null ? clean(r[h.col.fac]).toUpperCase() : "";
      const v = { stock: toNum(r[h.col.stock]) || 0, bal1: h.col.bal1 != null ? toNum(r[h.col.bal1]) || 0 : null };
      if (!map.has(`${fac}|${cd}`)) map.set(`${fac}|${cd}`, v);
      if (!map.has(`|${cd}`)) map.set(`|${cd}`, v);
    }
  }
  return { map, vessel: vessel.sort((a, b) => a - b) };
}
async function srReadWb(file) {
  const buf = await file.arrayBuffer();
  try { return XLSX.read(buf, { type: "array", cellDates: true }); }
  catch (e) { if (typeof ckFixXls === "function") return XLSX.read(ckFixXls(buf), { type: "array", cellDates: true }); throw e; }
}

// ---------------------------------------------------------------- 계산
function srMakerLead(o) {   // "KET=3, JST 10" → {KET:3, JST:10}
  const m = {}; for (const p of String(o.makerLead || "").split(/[,;\n]/)) { const x = p.match(/^\s*([^=:\d]+?)\s*[=:\s]\s*(\d+)\s*$/); if (x) m[x[1].toUpperCase()] = +x[2]; }
  return m;
}
function srVessel(o) {
  const typed = String(o.vesselTxt || "").split(/[,;\n]+/).map((s) => srDate(s.trim())).filter(Boolean);
  const all = typed.length ? typed : SR.vessel;
  return all.slice().sort((a, b) => a - b);
}
/** 납기와 견줄 날짜: PO의 Delivery date는 태국 도착일이라 운송 일수를 더하고, REQUEST의 NEED ETD는 ETD 그대로 */
const srArrive = (r, etd, mode, o) => (r.src === "PO" ? addDays(etd, mode === "air" ? 2 : +o.transit) : etd);
/** 줄 하나 → [{qty, mode, etd, why}] (재고 일부만 있으면 두 덩어리로) */
function srPlan(r, o, vessel, lead) {
  const t = srToday(), st = SR.stock && (SR.stock.get(`${r.fac}|${r.cd}`) || SR.stock.get(`|${r.cd}`));
  const mk = Object.keys(lead).find((k) => r.maker.toUpperCase().includes(k)), onOrder = mk ? lead[mk] : +o.leadOnOrder;
  const parts = [];
  if (r.ready) parts.push({ qty: r.qty, ready: parseISO(r.ready), why: "준비일 직접 입력" });
  else if (!st) parts.push({ qty: r.qty, ready: addDays(t, onOrder), why: SR.stock ? `주간 리스트에 없음 → 준비 ${onOrder}일` : `재고 정보 없음 → 준비 ${onOrder}일` });
  else if (st.stock >= r.qty) parts.push({ qty: r.qty, ready: t, why: `재고 ${fmtNum(st.stock)}` });
  else {
    const rest = r.qty - Math.max(0, st.stock), coverd = st.bal1 == null || st.bal1 >= r.qty;
    const lt = coverd ? onOrder : +o.leadNew, why = coverd ? `입고 대기 → 준비 ${lt}일` : `BALANCE 1 ${fmtNum(st.bal1)} 부족 → 추가 발주 ${lt}일`;
    if (st.stock > 0 && o.split) { parts.push({ qty: st.stock, ready: t, why: `재고 ${fmtNum(st.stock)}` }); parts.push({ qty: rest, ready: addDays(t, lt), why }); }
    else parts.push({ qty: r.qty, ready: addDays(t, lt), why: (st.stock > 0 ? `재고 ${fmtNum(st.stock)} 부족, ` : "") + why });
  }
  return parts.map((p) => {
    let mode = r.mode;
    if (!mode) {
      if (r.src === "AIR") mode = "air";
      else if (r.src === "SEA") mode = "sea";
      else if (o.poMode !== "auto" && r.src === "PO") mode = o.poMode;
      else {   // 자동: 선박으로 보내도 납기(PO는 도착일, 요청은 NEED ETD) 안이면 선박, 아니면 에어
        const v = srNextVessel(p.ready, vessel, +o.vesselCut);
        mode = r.need && !r.urgent && v && srArrive(r, v, "sea", o) <= r.need ? "sea" : "air";
      }
    }
    const etd = mode === "air" ? srNextAir(p.ready) : srNextVessel(p.ready, vessel, +o.vesselCut);
    const late = !!(etd && r.need && srArrive(r, etd, mode, o) > r.need);
    return { qty: p.qty, mode, etd, why: p.why, late, ready: p.ready };
  });
}
function srCompute() {
  const o = srOpt(), vessel = srVessel(o), lead = srMakerLead(o);
  SR.rows.forEach((r) => { r.plan = srPlan(r, o, vessel, lead); });
  return { o, vessel };
}
const srModeEn = (m) => (m === "air" ? "air" : "vessel");
const srItemTxt = (r, q) => `${r.src === "PO" && r.no ? `${r.no}${r.seq ? "-" + r.seq : ""} ` : ""}${r.cd}${r.name ? " " + r.name : ""} : ${fmtNum(q)}`;
/** 회신 본문 (영문). 모두 같은 날이면 한 줄, 아니면 ETD별로 품목을 묶는다 */
function srText(o) {
  const L = [], use = SR.rows.filter((r) => !r.skip);
  if (o.greet) L.push(o.greet, "");
  if (o.firstLine) L.push(o.firstLine);
  const g = new Map(), none = [];
  for (const r of use) for (const p of r.plan) {
    if (!p.etd) { none.push(srItemTxt(r, p.qty)); continue; }
    const k = `${p.etd.getTime()}|${p.mode}`; if (!g.has(k)) g.set(k, { etd: p.etd, mode: p.mode, items: [] }); g.get(k).items.push(srItemTxt(r, p.qty));
  }
  const gs = [...g.values()].sort((a, b) => a.etd - b.etd || (a.mode < b.mode ? -1 : 1));
  if (gs.length === 1 && !none.length) L.push(`It can be shipped by ${srModeEn(gs[0].mode)} ETD ${srEtd(gs[0].etd)}.`);
  else if (gs.length || none.length) {
    L.push("It can be shipped as below.");
    for (const x of gs) L.push("", `By ${srModeEn(x.mode)} ETD ${srEtd(x.etd)}`, ...x.items.map((s) => "- " + s));
    if (none.length) L.push("", "Shipping date will be informed later", ...none.map((s) => "- " + s));
  }
  return L.join("\n");
}

// ---------------------------------------------------------------- 화면
function srRender() {
  const { o, vessel } = srCompute();
  $("srVesselNow").textContent = vessel.length ? vessel.map(srEtd).join(", ") : "없음 — 주간 리스트를 넣거나 위 칸에 적어 주세요";
  $("srStockNow").textContent = SR.stock ? `주간 리스트 품목 ${SR.stockN}개` : "없음 (준비 기간만으로 계산)";
  const n = SR.rows.length;
  $("srCount").textContent = n ? `${n}줄` : "";
  $("srCard2").style.display = $("srCard3").style.display = n ? "" : "none";
  if (!n) return;
  const SRC = { PO: "PO", AIR: "에어 요청", SEA: "선박 요청", REQ: "요청" };
  $("srGrid").innerHTML = `<table class="grid"><tr><th>넣기</th><th>구분</th><th>공장</th><th>PO No</th><th>Item cd</th><th>Maker</th><th>품명</th><th>수량</th><th>요청 납기</th><th>방법</th><th>준비일(직접)</th><th>선적 가능 ETD</th><th>근거</th></tr>` +
    SR.rows.map((r, i) => {
      const etd = r.plan.map((p) => `${p.etd ? `<b>${p.mode === "air" ? "✈" : "🚢"} ${srEtd(p.etd)}</b>` : `<span class="warn">${p.mode === "sea" ? "선박 ETD 없음" : "-"}</span>`}${r.plan.length > 1 ? ` (${fmtNum(p.qty)})` : ""}${p.late ? ` <span class="warn" title="요청 납기보다 늦게 도착">늦음</span>` : ""}`).join("<br>");
      return `<tr class="${r.skip ? "mut" : r.plan.some((p) => p.late || !p.etd) ? "bad" : ""}"><td class="c"><input type="checkbox" data-i="${i}" data-k="use" ${r.skip ? "" : "checked"}></td><td>${SRC[r.src] || r.src}</td><td>${esc(r.fac)}</td><td>${esc(r.no)}${r.seq ? "-" + esc(r.seq) : ""}</td><td>${esc(r.cd)}</td><td>${esc(r.maker)}</td><td>${esc(r.name)}</td><td class="r">${fmtNum(r.qty)}</td><td>${esc(r.needTxt || "")}</td>` +
        `<td><select data-i="${i}" data-k="mode"><option value="">자동(${r.plan[0].mode === "air" ? "에어" : "선박"})</option><option value="air" ${r.mode === "air" ? "selected" : ""}>에어</option><option value="sea" ${r.mode === "sea" ? "selected" : ""}>선박</option></select></td>` +
        `<td><input type="date" data-i="${i}" data-k="ready" value="${esc(r.ready || "")}"></td><td>${etd}</td><td class="mut">${r.plan.map((p) => esc(p.why)).join("<br>")}</td></tr>`;
    }).join("") + `</table>`;
  $("srText").value = srText(o);
  SR.out = $("srText").value;
  $("btnSrOutlook").style.display = SR.mail ? "" : "none";
  $("srMailNow").textContent = SR.mail ? `회신할 메일: ${SR.mail.subject} (${SR.mail.sender})` : "";
  if (SR.mail && !$("srSubject").dataset.touched) $("srSubject").value = /^RE:/i.test(SR.mail.subject) ? SR.mail.subject : "RE: " + SR.mail.subject;
}
async function srAddFiles(files, kind) {
  const bad = [];
  for (const f of files) {
    try {
      const wb = await srReadWb(f);
      if (kind === "list") {
        const x = srParseList(wb);
        if (!x.map.size) { bad.push(`${f.name}: STOCK 칸이 있는 표를 못 찾음`); continue; }
        SR.stock = x.map; SR.stockN = new Set([...x.map.keys()].filter((k) => !k.startsWith("|"))).size || x.map.size; SR.vessel = x.vessel;
      } else {
        const rows = srParseRequest(wb, f.name);
        if (!rows.length) { bad.push(`${f.name}: 품목(Item cd)·수량 칸을 못 찾음`); continue; }
        SR.rows.push(...rows);
      }
    } catch (e) { bad.push(`${f.name}: ${e.message || e}`); }
  }
  if (bad.length) toast("⚠ " + bad.join(" / "));
  srRender();
}
/** 엑셀·메일에서 복사한 표(머리글 포함)를 붙여넣기 */
function srPaste(text) {
  const rows = text.split(/\r?\n/).filter((l) => l.trim()).map((l) => l.split("\t"));
  const ws = XLSX.utils.aoa_to_sheet(rows), wb = { SheetNames: ["붙여넣기"], Sheets: { "붙여넣기": ws } };
  const got = srParseRequest(wb, "붙여넣기");
  if (!got.length) { toast("⚠ 머리글(Item cd, Qty …)을 함께 복사해 붙여넣어 주세요"); return; }
  SR.rows.push(...got); srRender();
}
function srEml() {
  const o = srOpt(), subj = $("srSubject").value || "Shipping schedule", to = $("srTo").value;
  const b64 = (s) => { const u = new TextEncoder().encode(s); let x = ""; for (let i = 0; i < u.length; i += 0x8000) x += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(x); };
  const body = $("srText").value.replace(/\r?\n/g, "\r\n");
  const eml = [`To: ${to}`, `Subject: =?UTF-8?B?${b64(subj)}?=`, "X-Unsent: 1", "MIME-Version: 1.0", "Content-Type: text/plain; charset=UTF-8", "Content-Transfer-Encoding: base64", "", b64(body).replace(/.{76}/g, "$&\r\n")].join("\r\n");
  download(new Blob([eml], { type: "message/rfc822" }), safeName(subj) + ".eml");
  srSetOpt("to", to); void o;
}
function srXlsx() {
  const head = ["구분", "공장", "PO No", "Seq", "Item cd", "Maker", "품명", "수량", "요청 납기", "방법", "선적 가능 ETD", "근거", "넣기"];
  const aoa = [head];
  for (const r of SR.rows) for (const p of r.plan) aoa.push([r.src, r.fac, r.no, r.seq, r.cd, r.maker, r.name, p.qty, r.needTxt || "", p.mode === "air" ? "AIR" : "VESSEL", p.etd ? srEtd(p.etd) : "", p.why + (p.late ? " / 납기보다 늦음" : ""), r.skip ? "빼기" : ""]);
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  head.forEach((_, c) => { const a = XLSX.utils.encode_cell({ r: 0, c }); ws[a].s = { font: { bold: true }, fill: { fgColor: { rgb: "DBE9F7" } } }; });
  ws["!cols"] = [6, 5, 16, 5, 14, 12, 36, 9, 11, 8, 12, 36, 6].map((w) => ({ wch: w }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "선적 가능일");
  XLSX.writeFile(wb, `선적가능일_${fmtDate(srToday()).replace(/-/g, "")}.xlsx`);
}
async function srOutlook() {
  if (!SR.mail) return;
  const b = $("btnSrOutlook"); b.disabled = true;
  try {
    const j = await ibApi("/api/inbox/shipreply", { key: SR.mail.key, subject: SR.mail.subject, text: $("srText").value });
    toast(j.updated ? "✅ 아침에 만든 'Received. Thanks.' 초안에 선적 가능일을 넣었습니다. Outlook 임시 보관함에서 확인하고 보내세요."
      : "✅ Outlook 임시 보관함에 회신 초안을 만들었습니다. 확인하고 보내세요.");
  } catch (e) { alert("초안을 만들지 못했습니다: " + (e.message || e)); }
  finally { b.disabled = false; }
}
/** 아침 메일 정리에서 받은 태국 NEW PO · REQUEST 메일 고르기 (이 PC 메일 작성기 프로그램이 켜져 있을 때) */
async function srPickMail() {
  const box = $("srMailList"); box.innerHTML = "⏳ 이 PC의 메일 작성기 프로그램에 연결하는 중...";
  try {
    const t = (await ibApi("/api/inbox/today")).today;
    if (!t) { box.innerHTML = `<span class="warn">아직 메일 정리를 하지 않았습니다. 🌅 오늘 메일 정리에서 [지금 메일 정리]를 누르세요.</span>`; return; }
    const ms = t.mails.filter((m) => m.type === "new_po" || m.type === "th_request");
    box.innerHTML = ms.length ? `<table class="grid"><tr><th>받은 때</th><th>보낸 사람</th><th>제목</th><th>첨부</th><th></th></tr>` + ms.map((m, i) =>
      `<tr><td>${esc(m.received.slice(5))}</td><td>${esc(m.sender)}</td><td style="white-space:normal">${esc(m.subject)}</td><td>${m.files.map((f) => esc(f.name)).join("<br>")}</td><td><button type="button" class="sm pri" data-m="${i}">이 메일로 회신</button></td></tr>`).join("") + `</table>`
      : `<div class="hint">최근 정리한 메일에 태국 NEW PO·REQUEST 메일이 없습니다.</div>`;
    box.querySelectorAll("[data-m]").forEach((b) => b.addEventListener("click", async () => {
      const m = ms[+b.dataset.m];
      SR.mail = { key: m.key, subject: m.subject, sender: m.sender, id: m.id };
      $("srTo").value = m.sender_addr || $("srTo").value; delete $("srSubject").dataset.touched;
      const xs = m.files.filter((f) => /\.xlsx?$|\.xlsm$/i.test(f.name));
      if (xs.length) { SR.rows = []; await srAddFiles(await Promise.all(xs.map((f) => ibFile(f.id))), "req"); }
      else { srRender(); toast("첨부 엑셀이 없습니다. 표를 복사해 붙여넣어 주세요."); }
      if (!m.key) toast("⚠ 메일 작성기 프로그램이 예전 버전이라 Outlook 회신 초안은 못 만듭니다. .eml로 받으세요.");
      b.textContent = "✔ 고름";
    }));
    const want = new URLSearchParams(location.search).get("mail");
    if (want) { const k = ms.findIndex((m) => m.id === want); if (k >= 0) box.querySelector(`[data-m="${k}"]`).click(); }
  } catch (e) { box.innerHTML = `<span class="warn">⚠ ${esc(e.message || e)}</span>`; }
}
async function srWeekButtons() {   // 주차 데이터(js/week.js)가 있으면 이번 주 파일을 바로 넣는 단추
  if (typeof wkList !== "function") return;
  let rs = []; try { rs = await wkList(wkCur()); } catch (e) { return; }
  const mk = (role, zone, kind) => {
    const use = rs.filter((r) => r.role === role); if (!use.length) return;
    const b = document.createElement("button"); b.type = "button"; b.className = "sm"; b.style.marginTop = "8px";
    b.textContent = `📂 ${wkLabel(wkCur())} ${WK_ROLES[role].label} 넣기 · ${use[0].name}${use.length > 1 ? ` 외 ${use.length - 1}개` : ""}`;
    b.onclick = (e) => { e.stopPropagation(); srAddFiles((kind === "list" ? use.slice(0, 1) : use).map(wkFile), kind); };
    $(zone).appendChild(b);
  };
  mk("list", "dropSrList", "list"); mk("request", "dropSrReq", "req");
}
function initShipReply() {
  const o = srOpt();
  for (const k of ["firstLine", "greet", "poMode", "transit", "vesselCut", "leadOnOrder", "leadNew", "makerLead", "vesselTxt"]) {
    const el = $("sr_" + k); el.value = o[k];
    el.addEventListener("change", () => { srSetOpt(k, el.value); srRender(); });
  }
  $("sr_split").checked = !!o.split; $("sr_split").addEventListener("change", () => { srSetOpt("split", $("sr_split").checked); srRender(); });
  $("srTo").value = o.to || "";
  bindDrop("dropSrReq", "srFiles", "srReqName"); bindDrop("dropSrList", "srList", "srListName");
  $("srFiles").addEventListener("change", () => srAddFiles([...$("srFiles").files], "req"));
  $("srList").addEventListener("change", () => srAddFiles([...$("srList").files], "list"));
  $("srPaste").addEventListener("paste", (e) => { const t = e.clipboardData.getData("text/plain"); if (t) { e.preventDefault(); srPaste(t); } });
  $("btnSrClear").addEventListener("click", () => { SR.rows = []; SR.mail = null; srRender(); });
  $("srGrid").addEventListener("change", (e) => {
    const el = e.target, r = SR.rows[+el.dataset.i]; if (!r) return;
    if (el.dataset.k === "use") r.skip = !el.checked; else r[el.dataset.k] = el.value || "";
    srRender();
  });
  $("srSubject").addEventListener("input", () => ($("srSubject").dataset.touched = "1"));
  $("btnSrCopy").addEventListener("click", async () => { try { await navigator.clipboard.writeText($("srText").value); toast("📋 회신 문구를 복사했습니다"); } catch (e) { $("srText").select(); document.execCommand("copy"); toast("📋 복사했습니다"); } });
  $("btnSrEml").addEventListener("click", srEml);
  $("btnSrXlsx").addEventListener("click", srXlsx);
  $("btnSrOutlook").addEventListener("click", srOutlook);
  $("btnSrMail").addEventListener("click", srPickMail);
  if (new URLSearchParams(location.search).get("mail")) srPickMail();
  srWeekButtons();
  srRender();
}
