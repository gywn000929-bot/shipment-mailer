/* 🧮 발주 점검 — 주간 선박리스트 + ERP 발주 미납(.xls) 으로 업체(KET·경신 등) 발주 점검표를 만든다.
   계장님이 엑셀로 하던 일: 리스트에서 업체 줄 골라내기 → ERP 미납을 공장·납기월별 피벗 → VLOOKUP → 품목마다 부족 계산.
   여기서는 파일 두 개만 넣으면
   · 품목(공장+M코드)별로 월별 필요량(ETD 월) · 월별 기발주(ERP 납기일자 월) · 재고 → 달마다 모자라는 양
   · 모자라는 양을 포장단위(그 품목의 지난 발주수량들의 최대공약수)로 올린 "추천 추가 발주" (칸에서 고칠 수 있음)
   · 받기: 점검표 엑셀(계장님 작업본과 같은 열 + 공장·납기월별 추가 발주 시트), 업체에 보낼 잔량 일정 확인 메일(.eml) */
"use strict";
let ORD = null;   // {rows, months, vendors, edits:{key|m: qty}}

// ---------------------------------------------------------------- 파일 읽기
async function ordReadWb(file) {
  const buf = await file.arrayBuffer();
  try { return XLSX.read(buf, { type: "array", cellDates: true }); } catch (e) {
    // 전산 .xls 중 EXTERNSHEET 기록이 규격과 달라 못 읽는 파일: 그 기록만 건너뛰고 다시 읽는다(check.js 와 같은 방법)
    const cfb = XLSX.CFB.read(new Uint8Array(buf), { type: "array" }), ent = XLSX.CFB.find(cfb, "Workbook") || XLSX.CFB.find(cfb, "Book"), d = ent.content;
    for (let i = 0; i + 4 <= d.length;) { const id = d[i] | (d[i + 1] << 8), len = d[i + 2] | (d[i + 3] << 8); if (id === 0x17) { d[i] = 0xff; d[i + 1] = 0x0f; } i += 4 + len; }
    return XLSX.read(XLSX.CFB.write(cfb, { type: "array" }), { type: "array", cellDates: true });
  }
}
// 날짜 칸: 날짜 / 엑셀 일련번호 / "2026-11-20" "11/20/2026" "2026.11.20" "20-Nov-26"
function ordDate(v) {
  if (v instanceof Date) return toDate(v);
  if (typeof v === "number" && v > 20000 && v < 80000) { const p = XLSX.SSF.parse_date_code(v); return new Date(p.y, p.m - 1, p.d); }
  const s = clean(v); let m;
  if ((m = s.match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/))) return new Date(+m[1], +m[2] - 1, +m[3]);
  if ((m = s.match(/^(\d{1,2})[/.](\d{1,2})[/.](\d{4})/))) return new Date(+m[3], +m[1] - 1, +m[2]);
  return toDate(s);
}
const ORD_CODE = /^M\d{3}-\d{5,7}$/i;
// 이 엑셀이 ERP 발주 미납(조회) 파일인가: 머리글에 미납수량·납기일자
function ordIsErp(wb) { return wb.SheetNames.some((sn) => findHeaderRow(sheetRows(wb, sn), ["미납수량", "납기일자"]) >= 0); }
/** ERP 발주 미납 → [{fac, cd, name, qty(미납), ord(발주수량), due, vendor}]
    머리글이 두 줄(업체/품목코드, 수주처/품목코드)이라, M코드 열은 값을 보고 찾는다. 공장은 수주번호(F1DTP…) 앞 두 글자. */
function ordParseErp(wb, fileName) {
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn), h = findHeaderRow(rows, ["미납수량", "납기일자"]); if (h < 0) continue;
    const hd = rows[h].map(norm), at = (...names) => { for (const n of names) { const i = hd.indexOf(norm(n)); if (i >= 0) return i; } return -1; };
    const cQty = at("미납수량"), cOrd = at("발주수량"), cDue = at("납기일자"), cName = at("품목명", "품명"), cVend = at("거래처명"), cSo = at("수주번호");
    const body = rows.slice(h + 1).filter((r) => r && r.some((c) => clean(c)));
    const width = Math.max(...body.map((r) => r.length), hd.length);
    let cCd = -1, best = 0;
    for (let c = 0; c < width; c++) { const n = body.filter((r) => ORD_CODE.test(clean(r[c]))).length; if (n > best) { best = n; cCd = c; } }
    if (cCd < 0) throw new Error(`${fileName}: 수주처 품목코드(M…) 열을 찾지 못했습니다.`);
    const out = [];
    for (const r of body) {
      const cd = clean(r[cCd]).toUpperCase(); if (!ORD_CODE.test(cd)) continue;
      const so = cSo >= 0 ? clean(r[cSo]) : "", fm = so.match(/^(F\d+)/i);
      out.push({ fac: fm ? fm[1].toUpperCase() : "", so, cd, name: cName >= 0 ? clean(r[cName]) : "", qty: toNum(r[cQty]), ord: cOrd >= 0 ? toNum(r[cOrd]) : 0, due: cDue >= 0 ? ordDate(r[cDue]) : null, vendor: cVend >= 0 ? clean(r[cVend]).replace(/\s+/g, " ") : "" });
    }
    return out;
  }
  throw new Error(`${fileName}: ERP 발주 미납 표(머리글 미납수량·납기일자)를 찾지 못했습니다.`);
}
// 주간 선박리스트 → [{fac, cd, maker, name, etd:[{d, q}], sum, bal, stock, br}]
function ordParseList(wb) {
  const sh = loadSheet(wb, ["ITEM CD", "MAKER"], "선박리스트", [], ["ETD"], [], "");
  const c = (names) => col(sh, names, { required: false });
  const cFac = c(["Fac", "FAC"]), cVd = c(["거래처명(매칭)", "업체", "거래처명"]), cCd = c(["ITEM CD"]), cMk = c(["MAKER"]), cNm = c(["ITEM NM", "Part Name"]), cSum = c(["SUM", "sum"]), cBal = c(["BALANCE"]), cSt = c(["STOCK"]), cBr = c(["B-R"]), cB1 = c(["BALANCE 1"]);
  const etd = sh.headers.filter((h) => /^etd/i.test(clean(h))).map((h) => ({ h, d: toDate(clean(h).replace(/^ETD\s*/i, "")) })).filter((x) => x.d);
  // ETD 열은 매주 하나씩이다. 머리글의 연도 오타(예: 8-MAY-27)처럼 앞 열 + 7일에서 크게 벗어나면 앞 열 + 7일로 바로잡는다
  for (let i = 1; i < etd.length; i++) { const want = addDays(etd[i - 1].d, 7); if (Math.abs(etd[i].d - want) > 20 * 864e5) { log(`[확인] ETD 머리글 '${etd[i].h}' 날짜가 주 순서와 맞지 않아 ${fmtCellDate(want)}로 보고 계산합니다.`, "warn"); etd[i].d = want; } }
  const out = [];
  for (const r of sh.rows) {
    const cd = clean(r[cCd]).toUpperCase(); if (!cd) continue;
    const e = etd.map((x) => ({ d: x.d, q: toNum(r[x.h]) }));
    out.push({ fac: clean(r[cFac]).toUpperCase(), cd, listVendor: cVd ? clean(r[cVd]) : "", maker: clean(r[cMk]), name: clean(r[cNm]), etd: e, sum: cSum ? toNum(r[cSum]) : e.reduce((a, x) => a + x.q, 0), bal: toNum(r[cBal]), stock: toNum(r[cSt]), br: cBr ? toNum(r[cBr]) : (cB1 ? toNum(r[cB1]) : toNum(r[cBal]) + toNum(r[cSt])) - (cSum ? toNum(r[cSum]) : 0), raw: r });
  }
  out.etdHeads = etd; out.sheet = sh.sheet;
  return out;
}

// ---------------------------------------------------------------- 계산
const gcd = (a, b) => { a = Math.round(a); b = Math.round(b); while (b) [a, b] = [b, a % b]; return Math.abs(a); };
const monthKey = (d) => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`;
const monthLabel = (k) => `${+k.slice(5)}월납`;
// 품목의 실제 매입 업체: 리스트의 거래처명(매칭) 칸 → 없으면 거래처 표(예외 품목: KET 중 태양단자 경유 등). 설정 업체가 아니면 기본 업체
function ordRowVendor(r, main) {
  let v = r.listVendor || (typeof vendorFromTable === "function" ? vendorFromTable(r.cd, r.name, r.maker) : "");
  v = v ? matchAlias(v) : "";
  return v && CONFIG.vendors[v] ? v : main;
}
// ERP 출고 대기(출고 등록된 다음 선적분) → [{fac, cd, qty}]. 이미 확보된 물건이라 재고처럼 부족분에서 뺀다 (12/16 계장님 발주와 비교해 가장 잘 맞음)
function ordIsWait(wb) { return wb.SheetNames.some((sn) => findHeaderRow(sheetRows(wb, sn), ["출고수량", "거래처 품목코드"]) >= 0); }
function ordParseWait(wb, fileName) {
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn), h = findHeaderRow(rows, ["출고수량", "거래처 품목코드"]); if (h < 0) continue;
    const hd = rows[h].map((x) => norm(clean(x))), at = (...ns) => { for (const n of ns) { const i = hd.indexOf(norm(n)); if (i >= 0) return i; } return -1; };
    const cQ = at("출고수량"), cCd = at("거래처 품목코드"), cSo = at("수주번호"), cPo = at("고객주문번호"), cDt = at("출고일자");
    const out = [];
    for (const r of rows.slice(h + 1)) {
      if (!r) continue;
      const cd = clean(r[cCd]).toUpperCase(), qty = toNum(r[cQ]); if (!ORD_CODE.test(cd) || !(qty > 0)) continue;
      const so = clean(cSo >= 0 && clean(r[cSo]) ? r[cSo] : cPo >= 0 ? r[cPo] : ""), fm = so.match(/^(F\d+)/i);
      out.push({ fac: fm ? fm[1].toUpperCase() : "", cd, qty, date: cDt >= 0 ? ordDate(r[cDt]) : null });
    }
    return out;
  }
  throw new Error(`${fileName}: ERP 출고 대기 표(머리글 출고수량·거래처 품목코드)를 찾지 못했습니다.`);
}
function ordCompute(list, erp, until, wait) {
  wait = wait || [];
  // 발주 기준일(until): 선박리스트 ETD가 이 날짜 이하인 주만 필요량으로 본다. 그 뒤 ETD는 이번 발주에서 뺀다
  const inUntil = (d) => !until || d <= until;
  // 업체: ERP 파일의 거래처명 → 설정 업체. 대상 품목 = ERP에 있는 품목 + 그 업체 MAKER의 리스트 품목
  const vendNames = uniq(erp.map((e) => e.vendor).filter(Boolean));
  const cnt = (v) => erp.filter((e) => matchAlias(e.vendor) === v).length;
  const vends = uniq(vendNames.map((n) => matchAlias(n)).filter((n) => CONFIG.vendors[n])).sort((a, b) => cnt(b) - cnt(a));
  const makers = new Set(vends.flatMap((n) => CONFIG.vendors[n].makers));
  const erpCodes = new Set(erp.map((e) => e.cd));
  const rows = list.filter((r) => erpCodes.has(r.cd) || makers.has(r.maker.toUpperCase()));
  // 달: 리스트 ETD 월 + ERP 납기일자 월을 모두 펼친다(11월·12월·1월 납기가 있으면 세 달 다). 사이에 빈 달도 채운다.
  // 시작 = 이번 달과 첫 ETD 달 중 빠른 달. 그보다 앞선 납기(밀린 것)는 시작 달 공급으로 본다. 오타 방지로 시작부터 24개월까지만 펼치고 그 뒤는 "이후"로
  const nextMonth = (k) => { const y = +k.slice(0, 4), m = +k.slice(5); return m === 12 ? `${y + 1}-01` : `${y}-${pad2(m + 1)}`; };
  const etdMs = list.etdHeads.filter((x) => inUntil(x.d)).map((x) => monthKey(x.d)), dueMs = erp.filter((e) => e.due).map((e) => monthKey(e.due));
  const first = [monthKey(new Date()), ...etdMs].sort()[0];
  let cap = first; for (let i = 0; i < 23; i++) cap = nextMonth(cap);
  // 기준일이 있으면 그 달까지만 펼친다(그 뒤 납기 기발주는 "이후 납기")
  if (until && monthKey(until) < cap) cap = [monthKey(until), first].sort().pop();
  const last = [...etdMs, ...dueMs, first].filter((k) => k <= cap).sort().pop();
  const months = []; for (let k = first; k <= last; k = nextMonth(k)) months.push(k);
  // 포장단위: 그 품목의 발주수량들의 최대공약수(발주 2건 이상) → 같은 계열(품명 첫 낱말: UL3271, AVSS, MG6…)의 최대공약수 → 1(올림 없음)
  const fam = (name) => (clean(name).toUpperCase().match(/^[A-Z]+\d{0,3}/) || [""])[0];
  const ordQ = new Map(), famG = new Map(), nameOf = new Map();
  for (const e of erp) if (e.ord > 0) { (ordQ.get(e.cd) || ordQ.set(e.cd, []).get(e.cd)).push(e.ord); const f = fam(e.name); famG.set(f, gcd(famG.get(f) || 0, e.ord)); nameOf.set(e.cd, e.name); }
  const unitOf = (cd, name) => { const q = ordQ.get(cd) || []; const g = q.length >= 2 ? q.reduce(gcd, 0) : 0; if (g > 1) return g; const f = famG.get(fam(nameOf.get(cd) || name)); return f > 1 ? f : 1; };
  const out = [];
  for (const r of rows) {
    const mine = erp.filter((e) => e.cd === r.cd && (!e.fac || !r.fac || e.fac === r.fac));
    const need = {}, sup = {}; let later = 0, nodue = 0;
    for (const m of months) { need[m] = 0; sup[m] = 0; }
    for (const x of r.etd) if (inUntil(x.d)) need[monthKey(x.d)] += x.q;
    for (const e of mine) {
      if (!e.due) { nodue += e.qty; continue; }
      const k = monthKey(e.due);
      if (k < first) sup[first] += e.qty; else if (k > last) later += e.qty; else sup[k] += e.qty;
    }
    if (nodue) sup[first] += nodue;
    const unit = unitOf(r.cd, r.name), short = {}, sugg = {};
    const waitQ = wait.filter((w) => w.cd === r.cd && (!w.fac || !r.fac || w.fac === r.fac)).reduce((a, w) => a + w.qty, 0);
    let avail = r.stock + waitQ;
    for (const m of months) {
      avail += sup[m] - need[m];
      short[m] = avail < 0 ? -avail : 0;
      sugg[m] = short[m] ? Math.ceil(short[m] / unit) * unit : 0;
      avail += sugg[m];
    }
    const firstNeed = r.etd.find((x) => x.q > 0 && inUntil(x.d));
    // 기준일까지의 ETD만: 화면·엑셀의 ETD 열, SUM, B-R도 이 값으로 (B-R = 리스트 B-R + 빠진 ETD 수량)
    const etdUse = r.etd.filter((x) => inUntil(x.d)), sumCut = until ? etdUse.reduce((a, x) => a + x.q, 0) : r.sum, brCut = r.br + r.sum - sumCut;
    out.push({ ...r, wait: waitQ, etdUse, sumCut, brCut, need, sup, later, short, sugg, unit, erpQty: mine.reduce((a, e) => a + e.qty, 0), vendor: ordRowVendor(r, vends[0] || ""), firstNeed: firstNeed ? firstNeed.d : null });
  }
  return { rows: out, months, vends, vendNames, onlyErp: [...erpCodes].filter((cd) => !rows.some((r) => r.cd === cd)) };
}

// ---------------------------------------------------------------- 발주 기준일 (선박리스트 ETD 몇 주까지)
// 달력 칸 #ordUntil: 리스트를 새로 넣으면 첫 ETD~마지막 ETD로 범위를 잡고, 이전에 고른 날짜가 범위 안이면 그대로 둔다(아니면 마지막 ETD)
const ordIso = (d) => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
function ordUntil() { const v = $("ordUntil") && $("ordUntil").value; if (!v) return null; const [y, m, d] = v.split("-").map(Number); return new Date(y, m - 1, d); }
function ordSetUntil(list) {
  const el = $("ordUntil"), hs = list.etdHeads; if (!el || !hs.length) return;
  const lo = ordIso(hs[0].d), hi = ordIso(hs[hs.length - 1].d);
  el.min = lo; el.max = hi; if (!el.value || el.value < lo || el.value > hi) el.value = hi;
}
function ordUntilInfo() {
  const el = $("ordUntilInfo"); if (!el || !ORD || !ORD.list) return;
  const u = ordUntil(), hs = ORD.list.etdHeads, inc = hs.filter((x) => !u || x.d <= u), out = hs.length - inc.length;
  el.textContent = inc.length ? `ETD ${fmtCellDate(inc[0].d)} ~ ${fmtCellDate(inc[inc.length - 1].d)} · ${inc.length}주 포함${out ? ` (그 뒤 ${out}주 제외)` : " (전체)"}` : "이 날짜까지 ETD가 없습니다";
}
function ordReUntil() {
  if (!ORD || !ORD.list) return;
  const keep = { list: ORD.list, erp: ORD.erp, soo: ORD.soo, wait: ORD.wait };
  ORD = { ...ordCompute(keep.list, keep.erp, ordUntil(), keep.wait), ...keep, edits: {} };
  ordUntilInfo();
  const n = ORD.rows.filter((r) => ORD.months.some((m) => r.sugg[m])).length;
  log(`[기준일] ${$("ordUntil").value}까지 ETD로 다시 계산 · 추가 발주 ${n}품목`, "ok");
  renderOrder(); ordMakeMail(); renderResult();
}

// ---------------------------------------------------------------- 실행 · 화면
async function runOrder() {
  if (!CONFIG) return;
  const fl = $("ordList").files[0], fe = [...$("ordErp").files];
  if (!fl || !fe.length) { toast(!fl ? "주간 선박리스트 엑셀을 넣어 주세요." : "ERP 발주 미납 파일(.xls)을 넣어 주세요."); return; }
  clearLog(); setStatus("실행 중...", true); RESULT = { mails: [], unmatched: [], kind: "order", extraFiles: [] };
  try {
    const list = ordParseList(await ordReadWb(fl));
    log(`[리스트] 시트 '${list.sheet}' · ${list.length}품목 · ETD ${list.etdHeads.length}주 (${list.etdHeads.map((x) => fmtCellDate(x.d)).join(", ")})`);
    let erp = [];
    for (const f of fe) { const rows = ordParseErp(await ordReadWb(f), f.name); log(`[ERP 미납] ${f.name}: ${rows.length}줄 · 거래처 ${uniq(rows.map((r) => r.vendor)).join(", ") || "?"} · 미납 합계 ${fmtNum(rows.reduce((a, r) => a + r.qty, 0))}`); erp = erp.concat(rows); }
    ordSetUntil(list);
    const fw = $("ordWait") && $("ordWait").files[0];
    let wait = [];
    if (fw) { wait = ordParseWait(await ordReadWb(fw), fw.name); log(`[출고 대기] ${fw.name}: ${wait.length}줄 · 합계 ${fmtNum(wait.reduce((a, w) => a + w.qty, 0))} → 이미 확보된 수량으로 보고 부족분에서 뺍니다.`); }
    ORD = { ...ordCompute(list, erp, ordUntil(), wait), list, erp, wait, edits: {}, soo: null };
    ordUntilInfo();
    const fs = $("ordSoo") && $("ordSoo").files[0];
    if (fs) { ORD.soo = ordParseSoo(await ordReadWb(fs), fs.name); log(`[ERP 수주] ${fs.name}: 미발주 수주 ${ORD.soo.length}줄 → 추가 발주마다 체크할 수주(No)를 골랐습니다.`); }
    const via = ORD.rows.filter((r) => r.vendor !== ORD.vends[0]);
    if (via.length) log(`[확인] ${uniq(via.map((r) => r.vendor)).join(", ")} 경유 품목 ${via.length}개: ${uniq(via.map((r) => r.name)).join(", ")} — ${ORD.vends[0] || "이 업체"}가 아니라 그 업체로 발주합니다. 표에 주황색으로 표시하고, 엑셀에는 따로 시트를 만듭니다.`, "warn");
    if (!ORD.vends.length) log(`[확인] ERP 파일의 거래처명(${ORD.vendNames.join(", ")})을 설정 업체에서 찾지 못했습니다. 품목 코드가 같은 줄만 봅니다. 확인 메일은 만들지 않습니다.`, "warn");
    const nShort = ORD.rows.filter((r) => ORD.months.some((m) => r.sugg[m])).length;
    log(`[점검] ${ORD.vends.join(", ") || "업체 미확인"} · 대상 ${ORD.rows.length}품목 · 부족(추가 발주 추천) ${nShort}품목${ORD.onlyErp.length ? ` · 리스트에 없는 ERP 품목 ${ORD.onlyErp.length}개(이번 리스트에 필요 없음)` : ""}`, "ok");
    if (typeof workLog === "function") workLog("ordchk", ORD.vends.join(",") || ORD.vendNames.join(","), `${ORD.vends.join(", ") || ORD.vendNames.join(", ") || "업체 미확인"} 발주 점검 · ${ORD.rows.length}품목 · 추가 발주 추천 ${nShort}품목`);
    renderOrder(); ordMakeMail();
    setStatus("완료");
  } catch (e) { console.error(e); log("[오류] " + (e.message || e), "err"); setStatus("오류"); }
  renderResult();
}
const ordQty = (r, m) => { const k = r.fac + "|" + r.cd + "|" + m; return k in ORD.edits ? ORD.edits[k] : r.sugg[m]; };
function renderOrder() {
  const box = $("ordOut"); if (!ORD) { box.innerHTML = ""; return; }
  const onlyShort = $("ordOnlyShort").checked, ms = ORD.months;
  const rows = ORD.rows.filter((r) => !onlyShort || ms.some((m) => r.sugg[m] || ordQty(r, m)));
  const main = ORD.vends[0] || "", isMain = (r) => r.vendor === main;
  const tot = (m) => ORD.rows.filter(isMain).reduce((a, r) => a + toNum(ordQty(r, m)), 0), hasLater = ORD.rows.some((r) => r.later);
  const via = ORD.rows.filter((r) => !isMain(r)), hasVia = via.length > 0;
  box.innerHTML = `<div class="ordSum">${ms.map((m) => `<span><b>${monthLabel(m)}</b> ${esc(main)} 추가 발주 ${ORD.rows.filter((r) => isMain(r) && ordQty(r, m) > 0).length}품목 · ${fmtNum(tot(m)) || 0}</span>`).join("")}
     <button class="ok" id="ordDl">📥 점검표·발주 목록 엑셀 받기</button></div>
   ${hasVia ? ordViaHtml(via, main) : ""}
   <div class="ordWrap"><table class="ordTbl"><thead><tr><th rowspan="2">Fac</th>${hasVia ? '<th rowspan="2">업체</th>' : ""}<th rowspan="2">ITEM CD</th><th rowspan="2">ITEM NM</th><th rowspan="2">재고${ORD.wait && ORD.wait.length ? "<br><small>+출고 대기</small>" : ""}</th>${ms.map((m) => `<th colspan="3">${monthLabel(m)}</th>`).join("")}${hasLater ? '<th rowspan="2">이후 납기</th>' : ""}<th rowspan="2">B-R</th><th rowspan="2">단위</th></tr>
     <tr>${ms.map(() => "<th>필요</th><th>기발주</th><th class='sg'>추가 발주</th>").join("")}</tr></thead><tbody>
     ${rows.map((r) => `<tr class="${isMain(r) ? (ms.some((m) => r.short[m]) ? "short" : "") : "via"}"><td>${esc(r.fac)}</td>${hasVia ? `<td>${isMain(r) ? esc(main) : `<b>${esc(r.vendor)}</b>`}</td>` : ""}<td>${esc(r.cd)}</td><td class="nm">${esc(r.name)}</td><td class="n">${fmtNum(r.stock)}${r.wait ? `<br><small class="wq">+${fmtNum(r.wait)}</small>` : ""}</td>
       ${ms.map((m) => `<td class="n">${fmtNum(r.need[m])}</td><td class="n">${fmtNum(r.sup[m])}</td><td class="sg"><input type="text" inputmode="numeric" data-k="${esc(r.fac + "|" + r.cd + "|" + m)}" value="${ordQty(r, m) ? fmtNum(ordQty(r, m)) : ""}" placeholder="${r.short[m] ? "부족 " + fmtNum(r.short[m]) : ""}"></td>`).join("")}
       ${hasLater ? `<td class="n">${fmtNum(r.later)}</td>` : ""}<td class="n ${r.brCut < 0 ? "neg" : ""}">${r.brCut ? r.brCut.toLocaleString("en-US") : ""}</td><td class="n mut">${fmtNum(r.unit)}</td></tr>`).join("") || `<tr><td colspan="${6 + (hasVia ? 1 : 0) + (hasLater ? 1 : 0) + ms.length * 3}" class="hint">부족한 품목이 없습니다. "부족 품목만" 체크를 끄면 전체가 보입니다.</td></tr>`}
   </tbody></table></div>
   ${ordPickHtml()}
   ${ordBackHtml()}
   <div class="hint">추가 발주 = 재고 + 그달까지의 기발주로 그달까지의 필요량이 모자라는 만큼을 포장단위(지난 발주수량들의 최대공약수)로 올린 값입니다. 칸을 고치면 엑셀에도 고친 값이 들어갑니다. 빨간 줄 = 부족이 있는 품목.${hasVia ? ` 주황 줄 = ${esc(uniq(via.map((r) => r.vendor)).join(", "))} 경유 품목(${esc(main)} 발주 합계·확인 메일에서 뺌).` : ""}</div>`;
  $("ordDl").onclick = ordDownload;
}
// 다른 업체 경유 품목 알림 (KET 중 태양단자 경유분 등): 그 업체 ERP 미납을 안 넣었으면 기발주가 0으로 보여 추가 발주가 크게 나올 수 있다
function ordViaHtml(via, main) {
  const loaded = new Set(ORD.erp.map((e) => matchAlias(e.vendor)));
  return uniq(via.map((r) => r.vendor)).map((v) => {
    const rs = via.filter((r) => r.vendor === v), noErp = !loaded.has(v);
    return `<div class="ordVia">⚠ <b>${esc(v)} 경유 ${rs.length}품목</b> — ${esc(main)}에 발주하지 말고 <b>${esc(v)}</b>로 발주하세요: ${rs.map((r) => `${esc(r.fac)} ${esc(r.name)}${ORD.months.some((m) => ordQty(r, m) > 0) ? ` (추가 ${ORD.months.filter((m) => ordQty(r, m) > 0).map((m) => monthLabel(m) + " " + fmtNum(ordQty(r, m))).join(", ")})` : ""}`).join(" · ")}
      ${noErp ? `<br><span class="hint" style="margin:0">${esc(v)} ERP 발주 미납 파일을 ②에 같이 넣으면 ${esc(v)} 기발주도 계산에 들어갑니다. 지금은 기발주 0으로 계산해서 추가 발주가 실제보다 많을 수 있습니다.</span>` : ""}</div>`;
  }).join("");
}
// ---------------------------------------------------------------- ERP 수주현황 (수주→발주처리의 건) → 체크할 수주 고르기
// 넣은 수주현황 엑셀의 모든 줄을 ERP 화면처럼 품목명△ → 수주일자△ → 납기일자△ 순으로 펼치고(No = 그 순서의 줄 번호), 체크할 줄에 미리 체크해 둔다.
// 고르는 법: 품목(공장+M코드)·달마다 납기일자 빠른 줄부터 수주수량을 더해 추가 발주수량이 찰 때까지. 한 수주는 한 번만.
function ordIsSoo(wb) { return wb.SheetNames.some((sn) => findHeaderRow(sheetRows(wb, sn), ["수주수량", "수주번호"]) >= 0); }
function ordParseSoo(wb, fileName) {
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn), h = findHeaderRow(rows, ["수주수량", "수주번호"]); if (h < 0) continue;
    const hd = rows[h].map((x) => norm(clean(x).replace(/[△▽▲▼]/g, ""))), at = (...ns) => { for (const n of ns) { const i = hd.indexOf(norm(n)); if (i >= 0) return i; } return -1; };
    const cNo = at("No"), cQ = at("수주수량"), cSd = at("수주일자"), cDue = at("납기일자"), cSo = at("수주번호"), cSeq = at("수주순번"), cNm = at("품목명", "품명"), cCust = at("거래처코드"), cCn = at("거래처명"), cIc = at("품목코드"), cSpec = at("규격"), cUnit = at("단위");
    let cCd = at("거래처품목코드");
    const body = rows.slice(h + 1).filter((r) => r && r.some((c) => clean(c)));
    if (cCd < 0) { let best = 0; for (let c = 0; c < hd.length; c++) { const n = body.filter((r) => ORD_CODE.test(clean(r[c]))).length; if (n > best) { best = n; cCd = c; } } }
    if (cCd < 0 || cQ < 0) throw new Error(`${fileName}: 거래처품목코드(M…)·수주수량 열을 찾지 못했습니다.`);
    const g = (r, c) => (c >= 0 ? clean(r[c]) : "");
    const out = body.map((r, i) => {
      const so = g(r, cSo), fm = so.match(/^(F\d+)/i);
      return { idx: i, no: cNo >= 0 ? g(r, cNo) : String(i + 1), fac: fm ? fm[1].toUpperCase() : "", cust: g(r, cCust), custName: g(r, cCn), item: g(r, cIc), cd: g(r, cCd).toUpperCase(), name: g(r, cNm), spec: g(r, cSpec), unit: g(r, cUnit), qty: toNum(r[cQ]), sdate: cSd >= 0 ? ordDate(r[cSd]) : null, due: cDue >= 0 ? ordDate(r[cDue]) : null, so, seq: g(r, cSeq) };
    }).filter((x) => x.cd || x.name || x.so);
    // ERP 화면 순서: 품목명 오름차순 → 수주일자 오름차순 → 납기일자 오름차순 (같으면 파일 순서). 계장님 ERP 정렬 기준(12/16 확인). pos = 그 순서의 줄 번호(ERP No)
    const t = (d) => (d ? d.getTime() : 9e15);
    out.sort((a, b) => (a.name.toUpperCase() < b.name.toUpperCase() ? -1 : a.name.toUpperCase() > b.name.toUpperCase() ? 1 : 0) || t(a.sdate) - t(b.sdate) || t(a.due) - t(b.due) || a.idx - b.idx);
    out.forEach((x, i) => { x.pos = i + 1; x.key = `${x.so}|${x.seq}|${x.idx}`; });
    return out;
  }
  throw new Error(`${fileName}: ERP 수주현황 표(머리글 수주수량·수주번호)를 찾지 못했습니다.`);
}
function ordPicks() {
  if (!ORD || !ORD.soo) return null;
  const out = [];
  for (const r of ORD.rows) {
    const want = ORD.months.map((m) => ({ m, q: toNum(ordQty(r, m)) })).filter((x) => x.q > 0); if (!want.length) continue;
    const pool = ORD.soo.filter((s) => s.qty > 0 && ORD_CODE.test(s.cd) && s.cd === r.cd && (!s.fac || !r.fac || s.fac === r.fac)).sort((a, b) => a.pos - b.pos);
    let i = 0;
    for (const { m, q } of want) {
      const take = []; let sum = 0;
      while (sum < q && i < pool.length) { take.push(pool[i]); sum += pool[i].qty; i++; }
      out.push({ r, m, q, take, sum, diff: sum - q, ename: take.length ? take[0].name : (pool[0] ? pool[0].name : r.name) });
    }
  }
  return out;
}
const ordPickNote = (p) => !p.take.length ? "수주 없음 — ERP 수주현황에 이 공장 품목 미발주 수주가 없습니다" : p.diff < 0 ? `수주 ${fmtNum(-p.diff)} 모자람 (있는 수주 다 체크)` : p.diff > 0 ? `수주는 쪼갤 수 없어 그대로 발주 → 추가 발주보다 ${fmtNum(p.diff)} 많음` : "딱 맞음";
// No 묶음 표시: [24,25,26,30] → "No.24~26, 30"
const ordNoRange = (ns) => { const s = [...ns].sort((a, b) => a - b), o = []; for (let i = 0; i < s.length; i++) { let j = i; while (j + 1 < s.length && s[j + 1] === s[j] + 1) j++; o.push(j > i ? `${s[i]}~${s[j]}` : `${s[i]}`); i = j; } return o.length ? "No." + o.join(", ") : ""; };
// 체크 상태: 추천(고른 줄) + 사용자가 화면에서 바꾼 줄(ORD.flip)
function ordSooState() {
  const ps = ordPicks() || [], rec = new Map();
  for (const p of ps) p.take.forEach((x, i) => rec.set(x.key, { p, last: i === p.take.length - 1 }));
  const flip = ORD.flip || (ORD.flip = new Set());
  const on = (x) => rec.has(x.key) !== flip.has(x.key);
  return { ps, rec, on };
}
// 품목 상태: 딱 맞음 / 넘침(마지막 줄 일부만) / 모자람 / 수주 없음
const ordPickState = (p) => !p.take.length ? ["bad", "수주 없음"] : p.diff < 0 ? ["bad", `${fmtNum(-p.diff)} 모자람`] : p.diff > 0 ? ["over", `${fmtNum(p.diff)} 넘침`] : ["ok", "딱 맞음"];
// 품목명 묶음 (ERP 순서 그대로)
function ordSooGroups(on) {
  const groups = [];
  for (const x of ORD.soo) { const k = x.name.toUpperCase(); let G = groups[groups.length - 1]; if (!G || G.k !== k) groups.push(G = { k, name: x.name, rows: [] }); G.rows.push(x); }
  for (const G of groups) { G.on = G.rows.filter(on); G.q = G.on.reduce((a, x) => a + x.qty, 0); }
  return groups;
}
function ordPickHtml() {
  if (!ORD || !ORD.soo) return `<div class="hint" style="margin-top:10px">③ ERP 수주현황(수주→발주처리의 건) 엑셀도 넣으면, 그 목록을 ERP 화면과 같은 순서로 펼치고 <b>체크할 줄에 미리 체크</b>해 드립니다.</div>`;
  const { ps, rec, on } = ordSooState(), onlyNeed = !!ORD.sooOnly, groups = ordSooGroups(on);
  const need = groups.filter((G) => G.on.length), nOn = ORD.soo.filter(on).length;
  const ordTot = ORD.soo.filter(on).reduce((a, x) => a + x.qty, 0);
  const pOf = (G) => ps.filter((p) => p.take.some((x) => G.rows.includes(x)));
  const miss = ps.filter((p) => !p.take.length);
  const pill = (p) => { const [c, t] = ordPickState(p); return `<span class="sPill ${c}">${esc(t)}</span>`; };
  // 품목별 요약: 품목 · 공장·납기 · 추가 발주 · 클릭 수 · No · 상태
  const sumRows = [...ps].sort((a, b) => (a.take[0] ? a.take[0].pos : 1e9) - (b.take[0] ? b.take[0].pos : 1e9) || a.m.localeCompare(b.m));
  return `<section class="sooBox">
    <div class="sHead"><div><h3>수주→발주처리 체크</h3>
      <p>넣은 엑셀을 ERP처럼 <b>품목명 → 수주일자 → 납기일자</b> 순으로 정렬했어요. 체크된 줄을 ERP에서도 똑같이 체크하면 됩니다.</p></div>
      <button type="button" class="ok" id="sooXls">체크 목록 엑셀 받기</button></div>
    <div class="sFacts"><span><b>${need.length}</b>품목</span><span><b>${nOn}</b>줄 체크</span><span>발주 <b>${fmtNum(ordTot)}</b></span>${ps.some((p) => p.take.length && p.diff < 0) || miss.length ? `<span class="warnTxt">확인 필요 <b>${ps.filter((p) => !p.take.length || p.diff < 0).length}</b>건</span>` : ""}</div>
    <table class="sSum"><thead><tr><th>품목명</th><th>공장·납기</th><th class="r">추가 발주</th><th class="r">클릭</th><th>No</th><th>상태</th></tr></thead><tbody>
      ${sumRows.map((p) => `<tr${p.take.length ? ` data-go="soo-g-${esc(p.take[0].pos)}" tabindex="0"` : ""}><td>${esc(p.ename)}</td><td>${esc(p.r.fac)} ${monthLabel(p.m)}</td><td class="r">${fmtNum(p.q)}</td><td class="r big">${p.take.length || "–"}</td><td class="no">${esc(ordNoRange(p.take.map((x) => x.pos)).replace("No.", ""))}</td><td>${pill(p)}</td></tr>`).join("")}
    </tbody></table>
    <div class="sBar"><b>전체 목록</b> <span class="mut">${ORD.soo.length}줄 · 체크칸을 눌러 바꿀 수 있어요</span><label><input type="checkbox" id="sooOnly"${onlyNeed ? " checked" : ""}> 체크할 품목만 보기</label></div>
    <div class="ordWrap sWrap"><table class="sooTbl"><thead><tr><th class="c">체크</th><th class="r">No</th><th>품목명</th><th class="r sooP">발주할 수량</th><th class="r">수주수량</th><th>메모</th><th>납기일자</th><th>수주일자</th><th>수주번호</th><th class="r">순번</th><th>거래처품목코드</th><th>거래처명</th></tr></thead><tbody>
    ${groups.map((G) => { if (onlyNeed && !G.on.length) return ""; let cum = 0; const gp = pOf(G);
      return `<tr class="sGh${G.on.length ? "" : " zero"}" id="soo-g-${esc(G.rows[0].pos)}"><td colspan="12"><span class="gName">${esc(G.name) || "(품목명 없음)"}</span>${G.on.length ? `<span class="gCnt">${G.on.length}개 체크</span><span class="mut">${esc(ordNoRange(G.on.map((x) => x.pos)))} · 합계 ${fmtNum(G.q)}</span>${gp.map((p) => `<span class="gP">${esc(p.r.fac)} ${monthLabel(p.m)} ${fmtNum(p.q)} ${pill(p)}</span>`).join("")}` : `<span class="mut">체크 없음</span>`}</td></tr>` +
        G.rows.map((x) => { const c = on(x), rc = rec.get(x.key); if (c) cum += x.qty; const over = c && rc && rc.last && rc.p.diff > 0 ? rc.p.diff : 0;
          return `<tr class="${c ? "sooOn" : "off"}"><td class="c"><input type="checkbox" data-sk="${esc(x.key)}"${c ? " checked" : ""} aria-label="No.${x.pos} 체크"></td><td class="r">${x.pos}</td><td>${esc(x.name)}</td><td class="r sooP">${c ? fmtNum(x.qty) : ""}</td><td class="r">${fmtNum(x.qty)}</td>
            <td class="memo">${c ? `${over ? `<span class="sPill over">${fmtNum(over)} 많음</span> ` : ""}<span class="mut">누계 ${fmtNum(cum)}${!rc ? " · 직접 체크" : ""}</span>` : rc ? `<span class="mut">추천 해제함</span>` : ""}</td>
            <td>${x.due ? fmtDate(x.due) : ""}</td><td class="mut">${x.sdate ? fmtDate(x.sdate) : ""}</td><td>${esc(x.so)}</td><td class="r">${esc(x.seq)}</td><td>${esc(x.cd)}</td><td class="mut">${esc(x.custName || x.cust)}</td></tr>`; }).join(""); }).join("")}
    </tbody></table></div>
    <p class="hint">미리 체크 기준: 공장·품목마다 납기일자가 빠른 줄부터 수주수량을 더해 추가 발주수량이 찰 때까지 고릅니다. 같은 품목의 1월납은 12월납이 쓴 줄 다음부터 이어지고, 다른 공장 줄은 체크하지 않습니다. 추가 발주 칸을 고치면 체크도 다시 계산됩니다.</p></section>`;
}
// 엑셀 쓰기 + 틀 고정: 시트에 __freeze(고정할 줄 수)가 있으면 JSZip으로 그 시트 XML에 고정 창을 넣는다(라이브러리가 지원 안 함)
async function ordXlsxBlob(wb) {
  const buf = XLSX.write(wb, { type: "array", bookType: "xlsx" });
  const fz = wb.SheetNames.map((n, i) => [i, wb.Sheets[n].__freeze]).filter((x) => x[1]);
  if (!fz.length || typeof JSZip === "undefined") return new Blob([buf]);
  try {
    const z = await JSZip.loadAsync(buf);
    for (const [i, n] of fz) {
      const f = `xl/worksheets/sheet${i + 1}.xml`, x = await z.file(f).async("string");
      z.file(f, x.replace(/<sheetView workbookViewId="0"\s*\/>/, `<sheetView workbookViewId="0"><pane ySplit="${n}" topLeftCell="A${n + 1}" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A${n + 1}" sqref="A${n + 1}"/></sheetView>`));
    }
    return await z.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  } catch (e) { console.warn(e); return new Blob([buf]); }
}
// 체크 목록 엑셀: ① 수주 체크(넣은 목록 그대로, ERP 순서) ② 품목별 요약
function ordSooXls() {
  const { ps, rec, on } = ordSooState(), wb = XLSX.utils.book_new(), groups = ordSooGroups(on);
  const F = (o = {}) => ({ name: "맑은 고딕", sz: 10, ...o }), fill = (rgb) => ({ patternType: "solid", fgColor: { rgb } });
  const thin = { style: "thin", color: { rgb: "000000" } }, med = { style: "medium", color: { rgb: "808080" } };
  const NF = "#,##0", put = (ws, r, c, v, s) => { const a = XLSX.utils.encode_cell({ r, c }); ws[a] = { t: typeof v === "number" ? "n" : "s", v: v ?? "", s }; if (typeof v === "number") ws[a].z = NF; };
  const ordTot = ORD.soo.filter(on).reduce((a, x) => a + x.qty, 0);
  // ① 수주 체크 — 처음 방식: 체크한 줄은 줄 전체 노란색, 글씨는 모두 검정·크게
  const hdr = ["체크", "No", "품목명", "발주할 수량", "수주수량", "메모", "납기일자", "수주일자", "수주번호", "수주순번", "거래처품목코드", "품목코드", "규격", "단위", "거래처코드", "거래처명"];
  const W = [8, 7, 32, 15, 13, 32, 13, 13, 20, 10, 18, 15, 13, 7, 12, 26];
  const ws = {}, H = 3; let r = 0;
  const line = { style: "thin", color: { rgb: "000000" } }, grp = { style: "medium", color: { rgb: "000000" } };
  put(ws, r++, 0, `수주→발주처리 체크 (${fmtDate(new Date())})`, { font: F({ sz: 16, bold: true }), alignment: { vertical: "center" } });
  put(ws, r++, 0, `노란 줄 = 체크할 줄 (${ORD.soo.filter(on).length}줄 · ${groups.filter((G) => G.on.length).length}품목 · 발주 합계 ${fmtNum(ordTot)})    ERP에서 품목명 → 수주일자 → 납기일자 순으로 정렬하면 No가 같습니다.`, { font: F({ sz: 12, bold: true }), alignment: { vertical: "center" } });
  r = H;
  hdr.forEach((h, c) => put(ws, r, c, h, { font: F({ sz: 12, bold: true, color: { rgb: "FFFFFF" } }), fill: fill("2E5C8A"), alignment: { horizontal: "center", vertical: "center", wrapText: true }, border: { top: line, bottom: line, left: line, right: line } }));
  r++;
  for (const G of groups) {
    G.rows.forEach((x, i) => {
      const c = on(x), rc = rec.get(x.key), over = c && rc && rc.last && rc.p.diff > 0 ? rc.p.diff : 0;
      const memo = c ? (over ? `수주 그대로 발주 (추가 발주보다 ${fmtNum(over)} 많음)` : "") : rc ? "추천 해제함" : "";
      const vals = [c ? "✔" : "", x.pos, x.name, c ? x.qty : null, x.qty, memo, x.due ? fmtDate(x.due) : "", x.sdate ? fmtDate(x.sdate) : "", x.so, x.seq, x.cd, x.item, x.spec, x.unit, x.cust, x.custName];
      vals.forEach((v, col) => {
        const st = { font: F({ sz: 11, color: { rgb: "000000" } }), border: { top: i === 0 ? grp : line, bottom: line, left: line, right: line }, alignment: { vertical: "center", horizontal: [0, 1, 9, 13].includes(col) ? "center" : typeof v === "number" ? "right" : "left" } };
        if (c) {
          st.fill = fill(YELLOW);
          if (col <= 4) st.font = F({ sz: col === 0 || col === 3 ? 13 : 11, bold: true, color: { rgb: "000000" } });
          if (col === 5 && over) st.font = F({ sz: 11, bold: true, color: { rgb: "C00000" } });
        }
        put(ws, r, col, v, st);
      });
      r++;
    });
  }
  ws["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: r - 1, c: hdr.length - 1 } });
  ws["!cols"] = W.map((w) => ({ wch: w }));
  ws["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 8 } }, { s: { r: 1, c: 0 }, e: { r: 1, c: 15 } }];
  ws["!autofilter"] = { ref: XLSX.utils.encode_range({ s: { r: H, c: 0 }, e: { r: r - 1, c: hdr.length - 1 } }) };
  ws["!rows"] = [{ hpt: 30 }, { hpt: 22 }, { hpt: 6 }, { hpt: 28 }];
  ws.__freeze = H + 1;
  XLSX.utils.book_append_sheet(wb, ws, "수주 체크");
  // ② 품목별 요약
  const h2 = ["품목명", "공장", "납기", "추가 발주", "클릭 수", "체크할 No", "체크 합계", "상태", "메모"], s2 = {}; let r2 = 0;
  put(s2, r2++, 0, "품목별 클릭 수", { font: F({ sz: 16, bold: true }) }); r2++;
  h2.forEach((h, c) => put(s2, r2, c, h, { font: F({ sz: 12, bold: true, color: { rgb: "FFFFFF" } }), fill: fill("2E5C8A"), alignment: { horizontal: "center", vertical: "center" }, border: { top: thin, bottom: thin, left: thin, right: thin } })); r2++;
  const sorted = [...ps].sort((a, b) => (a.take[0] ? a.take[0].pos : 1e9) - (b.take[0] ? b.take[0].pos : 1e9) || a.m.localeCompare(b.m));
  for (const p of sorted) {
    const [cls, t] = ordPickState(p), col = cls === "ok" ? "548235" : cls === "over" ? "C65911" : "C00000";
    [p.ename, p.r.fac, monthLabel(p.m), p.q, p.take.length || null, ordNoRange(p.take.map((x) => x.pos)), p.take.length ? p.sum : null, t, cls === "ok" ? "" : ordPickNote(p)].forEach((v, c) =>
      put(s2, r2, c, v, { font: F({ bold: c === 4 || c === 7, sz: c === 4 ? 13 : 11, color: { rgb: c === 7 ? col : "000000" } }), border: { top: thin, bottom: thin, left: thin, right: thin }, alignment: { vertical: "center", horizontal: c === 4 || c === 1 ? "center" : typeof v === "number" ? "right" : "left" } }));
    r2++;
  }
  s2["!ref"] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(r2 - 1, 2), c: h2.length - 1 } });
  s2["!cols"] = [30, 7, 9, 12, 9, 20, 12, 13, 48].map((w) => ({ wch: w }));
  s2.__freeze = 3; XLSX.utils.book_append_sheet(wb, s2, "품목별 요약");
  return wb;
}
// 백데이터: ERP 미납을 공장·납기월별로 품목마다 합친 표 (계장님 작업본의 피벗 시트와 같은 것)
function ordPivot() {
  const g = new Map(), inList = new Set(ORD.rows.map((r) => r.cd));
  for (const e of ORD.erp) {
    const m = e.due ? monthKey(e.due) : "", key = (e.fac || "?") + "|" + m;
    if (!g.has(key)) g.set(key, { fac: e.fac || "?", m, items: new Map() });
    const it = g.get(key).items; const x = it.get(e.cd) || { cd: e.cd, name: e.name, qty: 0, ord: 0, n: 0, inList: inList.has(e.cd) };
    x.qty += e.qty; x.ord += e.ord; x.n++; it.set(e.cd, x);
  }
  return [...g.values()].sort((a, b) => a.fac.localeCompare(b.fac) || (a.m || "9999").localeCompare(b.m || "9999")).map((p) => ({ ...p, label: `${p.fac} ${p.m ? monthLabel(p.m) : "납기 없음"} 미납`, items: [...p.items.values()].sort((a, b) => a.cd.localeCompare(b.cd)) }));
}
function ordBackHtml() {
  if (!ORD.erp || !ORD.erp.length) return "";
  const ps = ordPivot();
  return `<details class="ordBack" style="margin-top:12px"><summary><b>📂 백데이터 — ERP 미납 공장·납기월별 합계</b> (${ps.length}개 표 · ${ORD.erp.length}줄)</summary>
    <div style="display:flex;flex-wrap:wrap;gap:14px;margin-top:8px">${ps.map((p) => `<div><div><b>${esc(p.label)}</b> · ${p.items.length}품목 · ${fmtNum(p.items.reduce((a, x) => a + x.qty, 0))}</div>
      <table class="ordTbl"><thead><tr><th>거래처 품목코드</th><th>품목명</th><th>미납수량 합계</th></tr></thead><tbody>
      ${p.items.map((x) => `<tr${x.inList ? "" : ' class="mut" title="이번 리스트에 없는 품목"'}><td>${esc(x.cd)}</td><td class="nm">${esc(x.name)}</td><td class="n">${fmtNum(x.qty)}</td></tr>`).join("")}</tbody></table></div>`).join("")}</div>
    <div class="hint">흐린 줄 = 이번 선박리스트에 없는 품목. 엑셀 받기에 같은 표가 시트로 들어갑니다(공장·납기월마다 한 시트 + ERP 미납 원본).</div></details>`;
}
function ordBind() {
  $("ordOut").addEventListener("change", (e) => { const k = e.target.dataset && e.target.dataset.k; if (!k) return; ORD.edits[k] = toNum(e.target.value); renderOrder(); ordMakeMail(); renderResult(); });
  $("ordOut").addEventListener("change", (e) => {
    const t = e.target;
    if (t.id === "sooOnly") { ORD.sooOnly = t.checked; renderOrder(); return; }
    const k = t.dataset && t.dataset.sk; if (!k) return;
    const f = ORD.flip || (ORD.flip = new Set()); if (f.has(k)) f.delete(k); else f.add(k);
    const y = window.scrollY; renderOrder(); window.scrollTo(0, y);
  });
  const sooGo = (e) => { const tr = e.target.closest && e.target.closest("tr[data-go]"); if (!tr || (e.type === "keydown" && e.key !== "Enter")) return false; const g = document.getElementById(tr.dataset.go); if (g) { g.scrollIntoView({ block: "start" }); g.classList.add("flash"); setTimeout(() => g.classList.remove("flash"), 1200); } return true; };
  $("ordOut").addEventListener("keydown", sooGo);
  $("ordOut").addEventListener("click", (e) => { if (sooGo(e)) return; if (e.target.id === "sooXls") ordXlsxBlob(ordSooXls()).then((b) => download(b, safeName(`수주 체크 ${fmtDate(new Date()).slice(5).replace("-", "")}.xlsx`))); });
  $("ordOnlyShort").addEventListener("change", renderOrder);
  if ($("ordUntil")) $("ordUntil").addEventListener("change", ordReUntil);
  $("btnOrd").onclick = runOrder;
  bindDrop("dropOrdList", "ordList", "ordListName"); bindDrop("dropOrdErp", "ordErp", "ordErpName");
  if ($("dropOrdSoo")) bindDrop("dropOrdSoo", "ordSoo", "ordSooName");
  if ($("dropOrdWait")) bindDrop("dropOrdWait", "ordWait", "ordWaitName");
  for (const id of ["ordList", "ordErp", "ordSoo", "ordWait"]) if ($(id)) $(id).addEventListener("change", () => { if ($("ordList").files.length && $("ordErp").files.length) setTimeout(runOrder, 50); });
}

// ---------------------------------------------------------------- 받기: 엑셀 · 메일
function ordDownload() {
  const ms = ORD.months, wb = XLSX.utils.book_new(), etdH = ORD.rows[0] ? ORD.rows[0].etdUse.map((x) => "ETD " + fmtCellDate(x.d).toUpperCase()) : [];
  const hdr = ["Fac", "ITEM CD", "MAKER", "ITEM NM", ...etdH, ordUntil() ? `SUM (~${$("ordUntil").value.slice(5).replace("-", "/")})` : "SUM", "BALANCE", "STOCK", "출고 대기", "B-R", ...ms.map((m) => "기발주 " + monthLabel(m)), "이후 납기", ...ms.map((m) => "추가 발주 " + monthLabel(m))];
  const aoa = [hdr, ...ORD.rows.map((r) => [r.fac, r.cd, r.maker, r.name, ...r.etdUse.map((x) => x.q || null), r.sumCut, r.bal, r.stock || null, r.wait || null, r.brCut, ...ms.map((m) => r.sup[m] || null), r.later || null, ...ms.map((m) => ordQty(r, m) || null)])];
  const ws = XLSX.utils.aoa_to_sheet(aoa); styleSheet(ws, aoa.length, hdr.length, 8);
  for (let i = 1; i < aoa.length; i++) if (ms.some((m) => ordQty(ORD.rows[i - 1], m) > 0)) for (let c = hdr.length - ms.length; c < hdr.length; c++) { const a = XLSX.utils.encode_cell({ r: i, c }); if (ws[a]) ws[a].s = { ...ws[a].s, fill: { fgColor: { rgb: YELLOW } } }; }
  XLSX.utils.book_append_sheet(wb, ws, "발주 점검");
  // 수주 체크는 발주 점검 바로 다음 시트
  if (ORD.soo) { const w = ordSooXls(); for (const n of w.SheetNames) XLSX.utils.book_append_sheet(wb, w.Sheets[n], n); }
  // 공장·납기월별 추가 발주 목록 (ERP 입력용)
  // 다른 업체 경유 품목(태양단자 등)은 업체 이름을 붙인 시트로 따로
  const main = ORD.vends[0] || "", vs = [main, ...uniq(ORD.rows.map((r) => r.vendor)).filter((v) => v !== main)];
  for (const v of vs) for (const fac of uniq(ORD.rows.map((r) => r.fac)).sort()) for (const m of ms) {
    const rs = ORD.rows.filter((r) => r.vendor === v && r.fac === fac && ordQty(r, m) > 0); if (!rs.length) continue;
    const a2 = [["Ord Item Cd", "품목명", "발주수량"], ...rs.map((r) => [r.cd, r.name, ordQty(r, m)])];
    const w2 = XLSX.utils.aoa_to_sheet(a2); styleSheet(w2, a2.length, 3, 2);
    const pre = v === main ? "" : v + " ";
    let nm = `${pre}${fac} ${monthLabel(m)} 발주`; if (wb.SheetNames.includes(nm)) nm = `${pre}${fac} ${m} 발주`; XLSX.utils.book_append_sheet(wb, w2, nm.slice(0, 31));
  }
  // 백데이터: 공장·납기월별 ERP 미납 합계 시트 + ERP 미납 원본
  for (const p of ordPivot()) {
    const a3 = [["거래처 품목코드", "품목명", "미납수량 합계", "발주수량 합계", "리스트"], ...p.items.map((x) => [x.cd, x.name, x.qty, x.ord || null, x.inList ? "O" : ""])];
    const w3 = XLSX.utils.aoa_to_sheet(a3); styleSheet(w3, a3.length, 5, 2);
    let nm = p.label.slice(0, 31); if (wb.SheetNames.includes(nm)) nm = (p.fac + " " + p.m + " 미납").slice(0, 31); XLSX.utils.book_append_sheet(wb, w3, nm);
  }
  if (ORD.erp && ORD.erp.length) {
    const a4 = [["Fac", "수주번호", "거래처명", "거래처 품목코드", "품목명", "발주수량", "미납수량", "납기일자"], ...ORD.erp.map((e) => [e.fac, e.so, e.vendor, e.cd, e.name, e.ord || null, e.qty, e.due ? fmtDate(e.due) : ""])];
    const w4 = XLSX.utils.aoa_to_sheet(a4); styleSheet(w4, a4.length, 8, 6); XLSX.utils.book_append_sheet(wb, w4, "ERP 미납 원본");
  }
  ordXlsxBlob(wb).then((b) => download(b, safeName(`${ORD.vends[0] || "업체"} 발주 점검 ${fmtDate(new Date()).slice(5).replace("-", "")}.xlsx`)));
}
// 업체에 보내는 잔량 일정 확인 메일: 이번 리스트에 필요가 있고 기발주(미납)가 있는 품목, 필요 시점 빠른 순
function ordMakeMail() {
  RESULT.mails = RESULT.mails.filter((m) => m.kind !== "order");
  if (!ORD || !ORD.vends.length) return;
  const S = CONFIG.settings, v = CONFIG.vendors[ORD.vends[0]];
  const t = new Date(), monday = addDays(new Date(t.getFullYear(), t.getMonth(), t.getDate()), -((t.getDay() + 6) % 7)), [month, week] = weekLabel(monday);
  const rows = ORD.rows.filter((r) => r.firstNeed && r.erpQty > 0 && r.vendor === ORD.vends[0]).sort((a, b) => a.firstNeed - b.firstNeed);
  if (!rows.length) return;
  const hdr = ["FAC", "Part Name", "미납수량", "필요 수량", "필요 시점", "입고 예정일"];
  const table = htmlTable(hdr, rows.map((r) => [r.fac, r.name, fmtNum(r.erpQty), fmtNum(r.sumCut), fmtCellDate(r.firstNeed), ""]), ["입고 예정일"]);
  const greet = (clean(S["출하요청인사"]) || "안녕하세요.") + " " + (S["발신자소개"] || "");
  const tpl = S["발주확인본문"] || `${greet}\n\n하기 품목 발주 잔량의 입고 예정일 확인 부탁드립니다.\n필요 시점이 빠른 순서입니다.\n\n{표}\n\n감사합니다.`;
  const subject = (S["발주확인제목형식"] || "대아홀딩스 {월}월 {주}째주 발주 잔량 일정 확인의 건").replace("{월}", month).replace("{주}", week).replace("{업체}", v.poShort);
  RESULT.mails.push({ kind: "order", vendor: v.name, subject, to: v.to, cc: uniq([...splitList(S["공통참조"]), ...v.cc]), body: templateHtml(tpl, {}, table), attachments: [], note: `발주 잔량 확인: ${rows.length}품목 (이번 리스트에 필요가 있고 기발주가 남은 품목)`, noTo: !v.to.length, include: v.to.length > 0, keys: [`ordchk|${fmtDate(monday)}|${v.name}`] });
}
