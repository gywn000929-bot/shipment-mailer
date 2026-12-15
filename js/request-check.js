/* 태국 Request / Forecast 검증 (request-check.html)
   - 넣는 파일: 태국이 보내는 "Request SEA ETD …(F1).xlsx"·"(F2).xlsx" + "FORECAST DAE-A HOLDINGS F1.xlsx"·"F2.xlsx"
     · Request: 시트 "Request ETD 11-DEC-26"·"Forecast ETD 18-DEC-26"… 마다 1st·2nd… 차수 열. 마지막 차수 = 지금 요청 수량
               SUMMARY 시트(코드 중복·#REF! 확인), PRICE 시트(태국이 요청 계산에 쓴 재고)
     · FORECAST: Item Cd | Stock+Over Out | 월별 사용량(12월, 1월, 2월 …) | Pack Unit Qty
   - 규칙 (2026-12-10 손으로 만든 "태국_FC_Request_검증.xlsx"와 같은 기준. 같은 입력에서 누락 92·과소 112·과다 10·FC미등록 22·중복 15·팩 2)
     · 필요량 = 기준일부터 (가까운 선박 N척 중 마지막 ETD + 운송일)까지 월 FC를 날짜 비율로 더한 값
     · 순부족 = 필요량 − 현지재고(Stock+Over Out)
     · 요청누락: 순부족 ≥ max(최소 수량, 1팩)인데 모든 ETD 요청이 0
     · 요청과소: 순부족 ≥ 기준 수량, 요청은 있는데 가까운 선박 요청 합계 < 순부족 × 비율
     · 과다요청: 현지재고 ≥ 기준일~(기준월+2)월 말 FC 인데 요청 있음
     · FC미등록: 요청은 있는데 FORECAST에 코드가 없음
     · 중복 행: SUMMARY에 같은 코드가 2줄 이상
     · 팩 단위: 요청 수량이 Pack Unit Qty의 배수가 아님
   - 파일은 브라우저 밖으로 나가지 않는다. 메일은 초안(.eml)까지만 만든다 */
"use strict";
const RC = { files: [], res: null, tab: "miss" };
const RC_OPT_LS = "rc_opt_v1";
const RC_MON = { JAN: 0, FEB: 1, MAR: 2, APR: 3, MAY: 4, JUN: 5, JUL: 6, AUG: 7, SEP: 8, OCT: 9, NOV: 10, DEC: 11 };

// 주차 데이터(js/week.js)가 있으면 이 화면 파일 칸도 "태국 요청 파일"로 저장·불러오기
// week.js는 defer라 이 파일보다 먼저 붙이기(wkInit)를 끝내므로, 칸을 등록한 뒤 한 번 더 붙인다
if (typeof WK_PAGES !== "undefined" && !WK_PAGES["request-check.html"]) {
  WK_PAGES["request-check.html"] = [{ inp: "rcFiles", zone: "rcDrop", role: "request", multi: true }];
  if (typeof wkInit === "function") wkInit();
}

// ---------------------------------------------------------------- 날짜·숫자
const rcD = (y, m, d) => new Date(y, m, d);
const rcYmd = (d) => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
const rcMd = (d) => `${d.getDate()}-${Object.keys(RC_MON)[d.getMonth()]}`;
const rcNum = (v) => (typeof v === "number" && isFinite(v) ? v : toNum(v) || 0);
const rcFmt = (n) => (n == null || n === "" ? "" : Math.round(n).toLocaleString());
const rcCode = (v) => clean(v).toUpperCase();
function rcFac(name) {   // 파일·시트 이름에서 F1/F2/F5
  const m = String(name).toUpperCase().match(/(?:^|[^A-Z0-9])F\s?([1-9])(?![0-9])/);
  return m ? "F" + m[1] : "";
}
function rcEtd(sheetName) {   // "Forecast ETD 18-DEC-26" → Date
  const m = String(sheetName).toUpperCase().match(/ETD\s*(\d{1,2})\s*-\s*([A-Z]{3})\s*-\s*(\d{2,4})/);
  if (!m || RC_MON[m[2]] == null) return null;
  const y = m[3].length === 2 ? 2000 + +m[3] : +m[3];
  return rcD(y, RC_MON[m[2]], +m[1]);
}
// 시작일~끝날(둘 다 포함) 동안 쓸 양: 월 FC × 그 달에서 걸친 날수 / 그 달 날수
function rcNeed(months, from, to) {
  let tot = 0;
  for (let d = new Date(from); d <= to; d.setDate(d.getDate() + 1)) {
    const k = d.getFullYear() * 12 + d.getMonth(), dim = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
    tot += (months[k] || 0) / dim;
  }
  return tot;
}

// ---------------------------------------------------------------- 파일 읽기
const rcHn = (v) => clean(v).replace(/\s+/g, "").toUpperCase();
function rcHeader(rows, must) {   // must: 머리글 줄에 있어야 하는 글자들(공백·대소문자 무시)
  for (let i = 0; i < Math.min(15, rows.length); i++) {
    const h = (rows[i] || []).map(rcHn);
    if (must.every((x) => h.includes(rcHn(x)))) return { hi: i, h };
  }
  return null;
}
function rcReadRequest(wb, fileName) {
  const fac = rcFac(fileName);
  const etds = [];   // [{etd, sheet, items: Map(code → {last, prev, vender, maker, name})}]
  let summary = null, price = null;
  for (const sn of wb.SheetNames) {
    const up = sn.trim().toUpperCase();
    if (up === "SUMMARY") { summary = sn; continue; }
    if (up === "PRICE") { price = sn; continue; }
    const etd = rcEtd(sn); if (!etd) continue;
    const rows = sheetRows(wb, sn), hd = rcHeader(rows, ["Item cd"]); if (!hd) continue;
    const h = hd.h, ic = h.indexOf("ITEMCD"), up2 = h.indexOf("UNITPRICE");
    const end = up2 > 0 ? up2 : h.length;
    const qc = []; for (let i = 0; i < end; i++) if (/^\d+(ST|ND|RD|TH)$/.test(h[i])) qc.push(i);
    if (!qc.length) continue;
    const col = (n) => h.indexOf(n);
    const items = new Map();
    for (let r = hd.hi + 1; r < rows.length; r++) {
      const row = rows[r] || [], code = rcCode(row[ic]); if (!code) continue;
      const q = qc.map((i) => rcNum(row[i]));
      const it = items.get(code) || { last: 0, prev: 0, vender: clean(row[col("VENDER")]), maker: clean(row[col("MAKER")]), name: clean(row[col("ITEMNM")]) };
      it.last += q[q.length - 1]; it.prev += q.length > 1 ? q[q.length - 2] : 0;
      items.set(code, it);
    }
    etds.push({ etd, sheet: sn.trim(), rounds: qc.length, items });
  }
  if (!etds.length) return null;
  etds.sort((a, b) => a.etd - b.etd);
  // SUMMARY: 같은 코드 여러 줄, 참조 오류(#REF!) 칸 수
  const dups = [], dupSeen = new Map(); let refErr = 0;
  if (summary) {
    const ws = wb.Sheets[summary];
    for (const k of Object.keys(ws)) if (k[0] !== "!" && ws[k] && ws[k].t === "e") refErr++;
    const rows = sheetRows(wb, summary), hd = rcHeader(rows, ["ITEM CD"]);
    if (hd) {
      const ic = hd.h.indexOf("ITEMCD"), nc = hd.h.indexOf("ITEMNM"), mc = hd.h.indexOf("MAKER");
      for (let r = hd.hi + 1; r < rows.length; r++) {
        const row = rows[r] || [], code = rcCode(row[ic]); if (!code) continue;
        const a = dupSeen.get(code) || []; a.push({ name: clean(row[nc]), maker: clean(row[mc]), row: r + 1 }); dupSeen.set(code, a);
      }
      for (const [code, a] of dupSeen) if (a.length > 1) dups.push({ code, maker: a[0].maker, names: a.map((x) => `${x.row}행: ${x.name}`), n: a.length });
    }
  }
  // PRICE: 태국이 요청 계산에 쓴 재고(Stock + Over Out)
  const priceStock = new Map();
  if (price) {
    const rows = sheetRows(wb, price), hd = rcHeader(rows, ["Item Cd", "Stock"]);
    if (hd) {
      const ic = hd.h.indexOf("ITEMCD"), sc = hd.h.indexOf("STOCK"), oc = hd.h.indexOf("OVEROUT");
      for (let r = hd.hi + 1; r < rows.length; r++) {
        const row = rows[r] || [], code = rcCode(row[ic]); if (!code) continue;
        priceStock.set(code, rcNum(row[sc]) + (oc >= 0 ? rcNum(row[oc]) : 0));
      }
    }
  }
  return { kind: "req", fac, file: fileName, etds, dups, refErr, priceStock };
}
function rcReadForecast(wb, fileName, base) {
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn), hd = rcHeader(rows, ["Item Cd", "Stock+Over Out"]); if (!hd) continue;
    const raw = rows[hd.hi] || [];
    const mcols = []; raw.forEach((c, i) => { if (c instanceof Date && !isNaN(c)) mcols.push(i); });
    if (!mcols.length) continue;
    // 월 머리글: 첫 칸의 달부터 한 달씩. (F2 파일은 둘째 칸부터 연도가 틀리게 들어 있어 칸 순서로 센다)
    const d0 = dayOf(raw[mcols[0]]);
    let k0 = d0.getFullYear() * 12 + d0.getMonth();
    const kb = base.getFullYear() * 12 + base.getMonth();
    if (Math.abs(k0 - kb) > 6) k0 = kb;   // 첫 달 연도까지 이상하면 기준일의 달로 본다
    const h = hd.h, col = (n) => h.indexOf(n);
    const ic = col("ITEMCD"), sc = col("STOCK+OVEROUT"), pc = col("PACKUNITQTY"), nc = col("ITEMNM"), mkc = col("MAKER"), vc = col("VENDER");
    const items = new Map();
    for (let r = hd.hi + 1; r < rows.length; r++) {
      const row = rows[r] || [], code = rcCode(row[ic]); if (!code) continue;
      const months = {}; mcols.forEach((i, j) => { months[k0 + j] = rcNum(row[i]); });
      items.set(code, { code, name: clean(row[nc]), maker: clean(row[mkc]), vender: vc >= 0 ? clean(row[vc]) : "", stock: rcNum(row[sc]), pack: pc >= 0 ? rcNum(row[pc]) : 0, months });
    }
    return { kind: "fc", fac: rcFac(sn) || rcFac(fileName), file: fileName, sheet: sn, items, firstMonth: k0, nMonths: mcols.length };
  }
  return null;
}
async function rcRead(file, base) {
  const wb = XLSX.read(await file.arrayBuffer(), { type: "array", cellDates: true });
  return rcReadRequest(wb, file.name) || rcReadForecast(wb, file.name, base) || { kind: "?", file: file.name, fac: rcFac(file.name) };
}

// ---------------------------------------------------------------- 검증
function rcCheckFac(fac, req, fc, o) {
  const base = o.base, near = req.etds.slice(0, o.nNear);
  const arrival = new Date(near[near.length - 1].etd); arrival.setDate(arrival.getDate() + o.transit);
  const coverEnd = new Date(base.getFullYear(), base.getMonth() + 3, 0);   // 기준월 +2월 말일
  const reqOf = (code, list) => list.reduce((s, e) => s + ((e.items.get(code) || {}).last || 0), 0);
  const byEtd = (code) => req.etds.map((e) => (e.items.get(code) || {}).last || 0);
  const out = { fac, near, arrival, coverEnd, miss: [], under: [], over: [], noFc: [], pack: [], stockDiff: [], shortSum: 0, nearSum: 0, fcN: fc.items.size };
  for (const [code, f] of fc.items) {
    const need = rcNeed(f.months, base, arrival), short = need - f.stock;
    const nearQ = reqOf(code, near), allQ = reqOf(code, req.etds);
    const row = { fac, code, maker: f.maker, name: f.name, stock: f.stock, m0: f.months[base.getFullYear() * 12 + base.getMonth()] || 0, m1: f.months[base.getFullYear() * 12 + base.getMonth() + 1] || 0,
      need, short: Math.max(0, short), nearQ, allQ, diff: nearQ - Math.max(0, short), pack: f.pack, etd: byEtd(code) };
    if (short > 0) { out.shortSum += short; }
    out.nearSum += nearQ;
    if (short >= Math.max(o.minMiss, f.pack || 0) && allQ === 0) out.miss.push(row);
    if (short >= o.minUnder && allQ > 0 && nearQ < short * o.ratio) out.under.push(row);
    const cover = rcNeed(f.months, base, coverEnd);
    if (allQ > 0 && f.stock >= cover) out.over.push({ ...row, cover });
    if (f.pack > 0) {
      const bad = req.etds.map((e, i) => ({ etd: e.etd, q: row.etd[i] })).filter((x) => x.q && x.q % f.pack);
      if (bad.length) out.pack.push({ ...row, bad });
    }
    const ps = req.priceStock.get(code);
    if (ps != null && ps > f.stock) out.stockDiff.push({ ...row, priceStock: ps, gap: ps - f.stock });
  }
  const seen = new Set();
  for (const e of req.etds) for (const [code, it] of e.items) {
    if (fc.items.has(code) || seen.has(code)) continue;
    const allQ = reqOf(code, req.etds); if (!allQ) continue;
    seen.add(code);
    out.noFc.push({ fac, code, maker: it.maker, name: it.name, vender: it.vender, etd: byEtd(code), allQ });
  }
  out.miss.sort((a, b) => b.short - a.short);
  out.under.sort((a, b) => a.diff - b.diff);
  out.over.sort((a, b) => b.allQ - a.allQ);
  out.stockDiff.sort((a, b) => b.gap - a.gap);
  out.dups = req.dups.map((d) => ({ fac, ...d }));
  out.refErr = req.refErr;
  out.etds = req.etds;
  return out;
}
function rcAnalyze(parsed, o) {
  const reqs = {}, fcs = {}, warn = [];
  for (const p of parsed) {
    if (p.kind === "req") { if (!p.fac) warn.push(`${p.file}: 공장(F1·F2)을 파일 이름에서 찾지 못했습니다`); else reqs[p.fac] = p; }
    else if (p.kind === "fc") { if (!p.fac) warn.push(`${p.file}: 공장(F1·F2)을 찾지 못했습니다`); else fcs[p.fac] = p; }
    else warn.push(`${p.file}: Request·FORECAST 파일로 보이지 않아 뺐습니다`);
  }
  const facs = Object.keys(reqs).filter((f) => fcs[f]).sort();
  for (const f of Object.keys(reqs)) if (!fcs[f]) warn.push(`${f}: FORECAST 파일이 없어 검증하지 못했습니다`);
  for (const f of Object.keys(fcs)) if (!reqs[f]) warn.push(`${f}: Request 파일이 없어 검증하지 못했습니다`);
  const per = facs.map((f) => rcCheckFac(f, reqs[f], fcs[f], o));
  const all = (k) => per.flatMap((x) => x[k]);
  return { o, facs, per, warn, miss: all("miss"), under: all("under"), over: all("over"), noFc: all("noFc"), dups: all("dups"), pack: all("pack"), stockDiff: all("stockDiff") };
}

// ---------------------------------------------------------------- 화면
const RC_TABS = [
  { k: "miss", label: "요청누락", desc: "순부족이 있는데 어느 ETD에도 요청이 없음 (순부족 큰 순)" },
  { k: "under", label: "요청과소", desc: "요청은 있지만 가까운 선박 요청이 순부족의 기준 비율 미만 (차이 큰 순)" },
  { k: "over", label: "과다요청", desc: "현지재고만으로 기준월+2월까지 충분한데 요청 있음" },
  { k: "noFc", label: "FC미등록", desc: "요청서에는 있는데 FORECAST 파일에 코드가 없음" },
  { k: "dups", label: "중복 행", desc: "SUMMARY 시트에 같은 코드가 2줄 이상" },
  { k: "pack", label: "팩 단위", desc: "요청 수량이 Pack Unit Qty의 배수가 아님" },
  { k: "stockDiff", label: "재고기준차이", desc: "요청 계산에 쓴 PRICE 시트 재고가 FORECAST 재고보다 큼 (차이 큰 순, 참고용)" },
];
function rcOpts() {
  const v = (id, d) => { const n = parseFloat($(id).value); return isFinite(n) ? n : d; };
  const b = $("rcBase").value ? parseISO($("rcBase").value) : new Date();
  return { base: rcD(b.getFullYear(), b.getMonth(), b.getDate()), nNear: Math.max(1, Math.round(v("rcNear", 3))), transit: v("rcTransit", 10), minMiss: v("rcMinMiss", 1000), minUnder: v("rcMinUnder", 5000), ratio: v("rcRatio", 50) / 100 };
}
function rcSaveOpts() {
  const o = {}; ["rcNear", "rcTransit", "rcMinMiss", "rcMinUnder", "rcRatio", "rcTo", "rcCc"].forEach((id) => { o[id] = $(id).value; });
  store.set(RC_OPT_LS, o);
}
function rcLoadOpts() {
  const o = store.get(RC_OPT_LS, {}) || {};
  for (const [k, v] of Object.entries(o)) if ($(k) && v != null) $(k).value = v;
  $("rcBase").value = rcYmd(new Date());
}
async function rcAddFiles(fileList) {
  for (const f of fileList) {
    const i = RC.files.findIndex((x) => x.name === f.name);
    if (i >= 0) RC.files[i] = f; else RC.files.push(f);
  }
  await rcRun();
}
async function rcRun() {
  $("rcNames").textContent = RC.files.length ? RC.files.map((f) => f.name).join(", ") : "아직 없음";
  $("rcDrop").classList.toggle("has", RC.files.length > 0);
  if (!RC.files.length) { $("rcSum").innerHTML = ""; $("rcOut").innerHTML = ""; $("rcTabs").innerHTML = ""; RC.res = null; return; }
  const o = rcOpts();
  $("rcSum").innerHTML = "⏳ 읽는 중…";
  try {
    const parsed = [];
    for (const f of RC.files) parsed.push(await rcRead(f, o.base));
    $("rcKinds").innerHTML = parsed.map((p) => `<span class="pill">${p.kind === "req" ? "📨 Request" : p.kind === "fc" ? "📈 FORECAST" : "❔ 모름"} ${esc(p.fac || "?")} · ${esc(p.file)}${p.kind === "req" ? ` (ETD ${p.etds.map((e) => rcMd(e.etd)).join("·")})` : ""}</span>`).join(" ");
    RC.res = rcAnalyze(parsed, o);
    rcRender();
  } catch (e) { console.error(e); $("rcSum").innerHTML = `<span class="warn">⚠ 파일을 읽지 못했습니다: ${esc(e.message || e)}</span>`; }
}
function rcSummaryRows(r) {
  const rows = [];
  let refTxt = r.per.map((p) => `${p.fac} ${p.refErr.toLocaleString()}칸`).join(" / ");
  rows.push(["SUMMARY 시트 수식", r.per.some((p) => p.refErr) ? "오류" : "이상 없음", "", r.per.some((p) => p.refErr) ? `참조 오류(#REF!) ${refTxt}. SUMMARY TOTAL 열은 ETD별 같은 차수끼리 더하는 구조라 지금 요청량과 다름. 각 ETD 마지막 차수를 더해야 함.` : "참조 오류 없음"]);
  for (const p of r.per) {
    const pct = p.shortSum ? Math.round((p.nearSum / p.shortSum) * 100) : 0;
    rows.push([`${p.fac} 요청량 vs FC 순부족`, pct >= 90 ? "대체로 일치" : pct >= 70 ? "조금 부족" : "크게 부족", "",
      `${rcMd(r.o.base)}~${rcMd(p.arrival)} 순부족 ${rcFmt(p.shortSum)} vs ETD ${p.near.map((e) => rcMd(e.etd).split("-")[0]).join("·")} 요청 ${rcFmt(p.nearSum)} (${pct}%)` + (pct < 70 ? ". 운송 중 수량이 재고에 빠져 있을 수 있으니 태국에 확인 필요" : "")]);
  }
  const t = (k) => RC_TABS.find((x) => x.k === k);
  rows.push(["FC상 부족인데 요청 0", "요청 누락 의심", r.miss.length, t("miss").desc]);
  rows.push(["요청이 부족분의 기준 미만", "요청 과소 의심", r.under.length, `순부족 ${rcFmt(r.o.minUnder)} 이상, 가까운 선박 요청 < 순부족의 ${Math.round(r.o.ratio * 100)}%`]);
  rows.push(["재고로 충분한데 요청", "과다 요청 의심", r.over.length, t("over").desc]);
  rows.push(["FC에 없는 품목 요청", "FC 누락", r.noFc.length, t("noFc").desc]);
  rows.push(["같은 코드 중복 행", "정리 필요", r.dups.length, t("dups").desc]);
  rows.push(["팩 단위 배수", "확인 필요", r.pack.length, t("pack").desc]);
  rows.push(["요청 계산 재고 > FC 재고", "참고", r.stockDiff.length, "PRICE 시트 재고가 같이 보낸 FORECAST보다 큰 품목. 예전 재고로 계산했을 수 있음"]);
  return rows;
}
function rcRender() {
  const r = RC.res;
  if (!r.facs.length) {
    $("rcSum").innerHTML = `<span class="warn">⚠ 같은 공장의 Request 파일과 FORECAST 파일을 함께 넣어 주세요.</span>` + (r.warn.length ? `<br>${r.warn.map(esc).join("<br>")}` : "");
    $("rcTabs").innerHTML = ""; $("rcOut").innerHTML = ""; return;
  }
  const o = r.o;
  const head = `<div class="hint">기준일 ${rcYmd(o.base)} · 필요량 = 기준일~가까운 선박 ${o.nNear}척 마지막 ETD + ${o.transit}일(${r.per.map((p) => `${p.fac} ${rcMd(p.arrival)}`).join(", ")})까지 월 FC를 날짜 비율로 · 순부족 = 필요량 − 현지재고(Stock+Over Out)</div>`;
  $("rcSum").innerHTML = head + `<table class="grid" style="margin-top:6px"><tr><th>확인 항목</th><th>결과</th><th>건수</th><th>설명</th></tr>` +
    rcSummaryRows(r).map((x) => `<tr><td>${esc(x[0])}</td><td>${esc(x[1])}</td><td class="n"><b>${x[2] === "" ? "" : x[2]}</b></td><td style="white-space:normal">${esc(x[3])}</td></tr>`).join("") + `</table>` +
    (r.warn.length ? `<div class="warn" style="margin-top:6px">${r.warn.map(esc).join("<br>")}</div>` : "");
  $("rcTabs").innerHTML = RC_TABS.map((t) => `<button type="button" class="sm${RC.tab === t.k ? " pri" : ""}" data-rctab="${t.k}">${t.label} ${r[t.k].length}</button>`).join(" ");
  $("rcTabs").querySelectorAll("[data-rctab]").forEach((b) => b.addEventListener("click", () => { RC.tab = b.dataset.rctab; rcRender(); }));
  rcRenderTab();
  rcMailPreview();
}
function rcTable(k) {   // 화면·엑셀 공통: [머리글, 줄들]
  const r = RC.res, etdH = (p) => p.etds.map((e) => "ETD " + rcMd(e.etd));
  const maxEtd = r.per.reduce((a, p) => (p.etds.length > a.etds.length ? p : a), r.per[0]);
  const ex = (row) => maxEtd.etds.map((e, i) => (row.etd ? row.etd[i] || 0 : 0));
  const nearH = `요청합계(가까운 ${r.o.nNear}척)`;
  if (k === "miss" || k === "under" || k === "over") {
    const H = ["FAC", "Item Cd", "Maker", "Item nm", "현지재고", "이번달 FC", "다음달 FC", "필요량", "순부족", ...etdH(maxEtd), nearH, "요청 − 순부족", "Pack"];
    if (k === "over") H.push("기준월+2월 말까지 사용");
    return [H, r[k].map((x) => [x.fac, x.code, x.maker, x.name, x.stock, x.m0, x.m1, Math.round(x.need), Math.round(x.short), ...ex(x), x.nearQ, Math.round(x.diff), x.pack, ...(k === "over" ? [Math.round(x.cover)] : [])])];
  }
  if (k === "noFc") return [["FAC", "Item Cd", "Maker", "Item nm", "Vender", ...etdH(maxEtd), "요청 전체"], r.noFc.map((x) => [x.fac, x.code, x.maker, x.name, x.vender, ...ex(x), x.allQ])];
  if (k === "dups") return [["FAC", "Item Cd", "Maker", "줄 수", "SUMMARY 줄"], r.dups.map((x) => [x.fac, x.code, x.maker, x.n, x.names.join(" / ")])];
  if (k === "pack") return [["FAC", "Item Cd", "Maker", "Item nm", "Pack", "배수가 아닌 요청"], r.pack.map((x) => [x.fac, x.code, x.maker, x.name, x.pack, x.bad.map((b) => `ETD ${rcMd(b.etd)} ${b.q.toLocaleString()}`).join(", ")])];
  if (k === "stockDiff") return [["FAC", "Item Cd", "Maker", "Item nm", "재고(PRICE)", "재고(FC)", "차이", "이번달 FC", nearH], r.stockDiff.map((x) => [x.fac, x.code, x.maker, x.name, x.priceStock, x.stock, x.gap, x.m0, x.nearQ])];
  return [[], []];
}
function rcRenderTab() {
  const t = RC_TABS.find((x) => x.k === RC.tab), [H, rows] = rcTable(RC.tab);
  const diffCol = H.indexOf("요청 − 순부족");
  $("rcOut").innerHTML = `<div class="hint">${esc(t.desc)}</div>` + (rows.length ? `<table class="grid"><tr>${H.map((h) => `<th>${esc(h)}</th>`).join("")}</tr>` +
    rows.map((row) => `<tr>${row.map((v, i) => typeof v === "number" ? `<td class="n"${i === diffCol && v < 0 ? ' style="color:#c00"' : ""}>${rcFmt(v)}</td>` : `<td>${esc(v)}</td>`).join("")}</tr>`).join("") + `</table>` : `<div class="hint">해당 없음 👍</div>`);
}

// ---------------------------------------------------------------- 엑셀
function rcXlsx() {
  const r = RC.res, wb = XLSX.utils.book_new();
  const hs = { font: { bold: true, color: { rgb: "FFFFFF" } }, fill: { fgColor: { rgb: "2E5C8A" } }, alignment: { horizontal: "center", vertical: "center", wrapText: true } };
  const add = (name, title, desc, H, rows) => {
    const aoa = [[title], [desc], [], H, ...rows];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    H.forEach((_, c) => { const a = XLSX.utils.encode_cell({ r: 3, c }); if (ws[a]) ws[a].s = hs; });
    for (let i = 0; i < rows.length; i++) rows[i].forEach((v, c) => { const a = XLSX.utils.encode_cell({ r: 4 + i, c }); if (ws[a] && typeof v === "number") { ws[a].z = "#,##0"; if (H[c] === "요청 − 순부족" && v < 0) ws[a].s = { font: { color: { rgb: "C00000" } } }; } });
    ws["!cols"] = H.map((h) => ({ wch: /Item nm|설명|SUMMARY 줄|배수가/.test(h) ? 36 : /Item Cd|Maker|Vender/.test(h) ? 14 : 11 }));
    ws["!freeze"] = { xSplit: 0, ySplit: 4 };
    XLSX.utils.book_append_sheet(wb, ws, name);
  };
  const sum = rcSummaryRows(r);
  add("요약", `태국 Forecast / 선박 Request 검증 (기준일 ${rcYmd(r.o.base)})`, `필요량 = 기준일~가까운 선박 ${r.o.nNear}척 마지막 ETD+${r.o.transit}일까지 월 FC×날짜 비율 · 순부족 = 필요량 − 현지재고(Stock+Over Out)`,
    ["No", "확인 항목", "결과", "건수", "설명"], sum.map((x, i) => [i + 1, ...x]));
  for (const t of RC_TABS) { const [H, rows] = rcTable(t.k); add(t.label, t.label, t.desc, H, rows); }
  return XLSX.write(wb, { bookType: "xlsx", type: "array" });
}
const rcFileBase = () => `태국_Request_검증_${rcYmd(RC.res.o.base).slice(5).replace("-", "")}`;
function rcDownloadXlsx() {
  if (!RC.res || !RC.res.facs.length) return toast("먼저 파일을 넣어 주세요");
  download(new Blob([rcXlsx()], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), rcFileBase() + ".xlsx");
}

// ---------------------------------------------------------------- 영문 질의 메일 (초안)
const RC_MAIL_TOP = 10;
function rcMail() {
  const r = RC.res, o = r.o, ex = (s) => esc(s);
  const etdTxt = r.per[0].near.map((e) => rcMd(e.etd).split("-")[0]).join("/") + "-" + rcMd(r.per[0].near[r.per[0].near.length - 1].etd).split("-")[1];
  const subject = `Check request SEA ETD ${etdTxt} (${r.facs.join(" & ")}) vs FORECAST`;
  const tbl = (H, rows) => `<table border="1" cellspacing="0" cellpadding="3" style="border-collapse:collapse;font-size:10pt">` +
    `<tr>${H.map((h) => `<th style="background:#2E5C8A;color:#fff">${ex(h)}</th>`).join("")}</tr>` +
    rows.map((row) => `<tr>${row.map((v) => typeof v === "number" ? `<td align="right">${rcFmt(v)}</td>` : `<td>${ex(v)}</td>`).join("")}</tr>`).join("") + `</table>`;
  const nearH = `Request ETD ${etdTxt}`;
  const p = [];
  p.push(`<p>Dear Ms. Nit</p><p>We checked the request SEA file against the FORECAST file (stock + usage from ${rcMd(o.base)} until the vessel arrival).<br>Please check the items below and let us know.</p>`);
  let n = 1;
  for (const x of r.per) {
    const pct = x.shortSum ? Math.round((x.nearSum / x.shortSum) * 100) : 0;
    if (pct < 90) p.push(`<p><b>${n++}. ${x.fac}: total request is ${pct}% of the shortage</b><br>Shortage until ${rcMd(x.arrival)} (FORECAST) ${rcFmt(x.shortSum)} pcs vs request ${rcFmt(x.nearSum)} pcs. Does the stock include the quantity in transit?</p>`);
  }
  if (r.miss.length) p.push(`<p><b>${n++}. No request although stock is short (${r.miss.length} items, top ${Math.min(RC_MAIL_TOP, r.miss.length)})</b></p>` +
    tbl(["FAC", "Item cd", "Item nm", "Stock", "Shortage", nearH], r.miss.slice(0, RC_MAIL_TOP).map((x) => [x.fac, x.code, x.name, x.stock, Math.round(x.short), x.nearQ])));
  if (r.under.length) p.push(`<p><b>${n++}. Request is less than ${Math.round(o.ratio * 100)}% of the shortage (${r.under.length} items, top ${Math.min(RC_MAIL_TOP, r.under.length)})</b></p>` +
    tbl(["FAC", "Item cd", "Item nm", "Stock", "Shortage", nearH], r.under.slice(0, RC_MAIL_TOP).map((x) => [x.fac, x.code, x.name, x.stock, Math.round(x.short), x.nearQ])));
  if (r.over.length) p.push(`<p><b>${n++}. Stock is enough until the end of ${Object.keys(RC_MON)[r.per[0].coverEnd.getMonth()]} but requested (${r.over.length} items)</b></p>` +
    tbl(["FAC", "Item cd", "Item nm", "Stock", "Usage", "Request"], r.over.slice(0, RC_MAIL_TOP).map((x) => [x.fac, x.code, x.name, x.stock, Math.round(x.cover), x.allQ])));
  if (r.noFc.length) p.push(`<p><b>${n++}. Requested but not in the FORECAST file (${r.noFc.length} items)</b></p>` +
    tbl(["FAC", "Item cd", "Item nm", "Request"], r.noFc.slice(0, RC_MAIL_TOP).map((x) => [x.fac, x.code, x.name, x.allQ])));
  if (r.pack.length) p.push(`<p><b>${n++}. Request q'ty is not a multiple of the pack unit</b></p>` +
    tbl(["FAC", "Item cd", "Item nm", "Pack", "Request"], r.pack.map((x) => [x.fac, x.code, x.name, x.pack, x.bad.map((b) => `${rcMd(b.etd)} ${b.q.toLocaleString()}`).join(", ")])));
  if (r.per.some((x) => x.refErr)) p.push(`<p><b>${n++}. SUMMARY sheet</b><br>TOTAL columns show #REF! errors. Please check the formula.</p>`);
  p.push(`<p>Please see the attached file for the full list.</p><p>Thanks.</p>`);
  return { subject, html: p.join("") };
}
function rcMailPreview() {
  if (!RC.res || !RC.res.facs.length) { $("rcMail").innerHTML = ""; return; }
  const m = rcMail();
  $("rcMail").innerHTML = `<div><b>제목</b> ${esc(m.subject)}</div><div style="margin-top:6px">${m.html}</div>`;
}
function rcEml() {
  if (!RC.res || !RC.res.facs.length) return toast("먼저 파일을 넣어 주세요");
  const m = rcMail(), att = new Uint8Array(rcXlsx()), name = rcFileBase() + ".xlsx";
  const to = parseEmails($("rcTo").value), cc = parseEmails($("rcCc").value);
  const enc = (s) => { const u = new TextEncoder().encode(s); let x = ""; for (let i = 0; i < u.length; i += 0x8000) x += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(x); };
  const b64u = (u) => { let x = ""; for (let i = 0; i < u.length; i += 0x8000) x += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(x); };
  const w76 = (s) => s.replace(/(.{76})/g, "$1\r\n"), word = (s) => (/^[\x20-\x7e]*$/.test(s) ? s : `=?UTF-8?B?${enc(s)}?=`);
  const bd = "----=_RequestCheck_" + Math.random().toString(36).slice(2), L = [];
  L.push("X-Unsent: 1", "MIME-Version: 1.0", "To: " + to.join(", "));
  if (cc.length) L.push("Cc: " + cc.join(", "));
  L.push("Subject: " + word(m.subject), "Date: " + new Date().toUTCString(), `Content-Type: multipart/mixed; boundary="${bd}"`, "");
  L.push(`--${bd}`, 'Content-Type: text/html; charset="utf-8"', "Content-Transfer-Encoding: base64", "",
    w76(enc(`<html><head><meta http-equiv="Content-Type" content="text/html; charset=utf-8"></head><body style="font-family:Arial,sans-serif;font-size:10pt">${m.html}</body></html>`)), "");
  L.push(`--${bd}`, `Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet; name="${word(name)}"`,
    `Content-Disposition: attachment; filename="${word(name)}"; filename*=UTF-8''${encodeURIComponent(name)}`, "Content-Transfer-Encoding: base64", "", w76(b64u(att)), "");
  L.push(`--${bd}--`, "");
  download(new Blob([L.join("\r\n")], { type: "message/rfc822" }), safeName(m.subject) + ".eml");
  rcSaveOpts();
  toast("메일 초안(.eml)을 받았습니다. 더블클릭하면 Outlook 새 메일 창으로 열립니다.");
}
async function rcCopyMail() {
  if (!RC.res || !RC.res.facs.length) return toast("먼저 파일을 넣어 주세요");
  const m = rcMail(), tmp = document.createElement("div"); tmp.innerHTML = m.html;
  try {
    await navigator.clipboard.write([new ClipboardItem({ "text/html": new Blob([m.html], { type: "text/html" }), "text/plain": new Blob([tmp.innerText || tmp.textContent], { type: "text/plain" }) })]);
    toast("본문을 복사했습니다 (표 포함)");
  } catch (e) { toast("복사하지 못했습니다: " + (e.message || e)); }
}

function initRequestCheck() {
  rcLoadOpts();
  bindDrop("rcDrop", "rcFiles", "rcNames");
  $("rcFiles").addEventListener("change", () => { const fs = [...$("rcFiles").files]; if (fs.length) rcAddFiles(fs); });
  $("btnRcClear").addEventListener("click", () => { RC.files = []; $("rcFiles").value = ""; $("rcKinds").innerHTML = ""; rcRun(); });
  ["rcBase", "rcNear", "rcTransit", "rcMinMiss", "rcMinUnder", "rcRatio"].forEach((id) => $(id).addEventListener("change", () => { rcSaveOpts(); rcRun(); }));
  ["rcTo", "rcCc"].forEach((id) => $(id).addEventListener("change", rcSaveOpts));
  $("btnRcXlsx").addEventListener("click", rcDownloadXlsx);
  $("btnRcEml").addEventListener("click", rcEml);
  $("btnRcCopy").addEventListener("click", rcCopyMail);
}
