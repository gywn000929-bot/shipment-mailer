/* 입고 파일 만들기 — JST
   ① 예상 출하: 주간 리스트(선박 및 에어리스트) 엑셀의 JST 품목(코드표에 있는 M코드)으로
      JST가 이번에 보낼 수량을 미리 계산한다. JST는 우리 AIR·선박 수량을 보고 부족 일정이 빠른 품목부터, 박스 단위로 보낸다.
      - 수요 순서: AIR(Purchase request) → 선박 ETD 열 순서. 범위(몇 주 치)는 고를 수 있다.
      - 필요 = 범위 안 수요 합 − STOCK(재고). 부족일정 = 누적 수요가 STOCK을 처음 넘는 곳(AIR 또는 ETD).
      - 박스: 기본은 OUT BOX(큰 박스)로 올림. BALANCE(미납)보다 많아지면 IN BOX(작은 박스)로, 그래도 많으면 BALANCE까지.
        12/15 디이텍 출하 11줄 중 10줄이 OUT BOX 배수(나머지 1줄은 IN BOX 배수)였다.
      - 공장이 여러 곳이면 공장별로 필요를 구해 품목별로 더한 뒤 박스로 올린다.
   ② 출하 리스트 붙여넣기: JST 메일의 「출하_디이텍」 표(CODE | JST NAME | 客先 | 날짜 수량)를 붙여넣으면
      JST 8자리 CODE → 대아 ITEM CD(M코드)·ITEM NM으로 바꿔 입고 파일 목록에 JST 한 업체로 넣는다.
      - 수량 칸이 "84000미정"처럼 숫자+글자면 요청 수량은 숫자, 입고수량은 비워 두고 경고한다.
      - 맨 아래 합계 줄(코드 없음)과 머리글 줄은 건너뛴다.
      - ①이 있으면 품목별 예상 ↔ JST 출하를 대조하고, 공장은 주간 리스트에서 그 품목이 있는 공장으로 넣는다(공장 고르는 칸을 숨김).
     리스트에 없거나 여러 공장에 있는 품목만 F2로 넣고, 입고 목록 표에서 공장을 고르게 한다(노란 칸).
     리스트에 없는 품목은 예전에 발주해 들어오는 「이전 발주분」으로 보고, 고른 공장을 JST CODE별로 이 PC에 기억해 다음에 쓴다.
     ①이 없을 때만 위에서 공장을 고른다.
   코드표: js/jst_codes.js (jst_코드.xlsx). 화면에서 새 코드표 엑셀을 넣으면 이 PC(localStorage)가 기억해 먼저 쓴다. */
"use strict";
const LS_JST = "inb_jst_codes_v1";
const LS_JST_FAC = "inb_jst_fac_v1";   // 주간 리스트에 없는 품목(이전 발주분)에 마지막으로 고른 공장: JST CODE → F1/F2/F5
const JST = { fc: null, paste: null };   // fc: 주간 리스트에서 읽은 JST 품목, paste: 마지막으로 붙여넣은 출하 리스트

function jstCodes() { const saved = store.get(LS_JST, null); return saved && saved.map ? saved.map : JST_CODES; }
const jstKey = (v) => clean(v).replace(/\s+/g, "");
function jstByCd() { const m = {}; for (const [code, v] of Object.entries(jstCodes())) if (v[0]) m[up(v[0])] = { code, cd: v[0], nm: v[1], out: v[2] || 0, inb: v[3] || 0 }; return m; }
// 같은 JST 품목이 공장마다 M코드가 다를 수 있다(SSF-21T-P1.4AB (W): F2 M030-002514, F5 M030-002487).
// 코드표에 없는 M코드는 품명(공백·"(JST)" 무시)으로 찾는다.
const jstNmKey = (s) => up(s).replace(/\(JST\)/g, "");
function jstByName() { const m = {}; for (const [code, v] of Object.entries(jstCodes())) if (v[1]) m[jstNmKey(v[1])] = { code, cd: v[0], nm: v[1], out: v[2] || 0, inb: v[3] || 0 }; return m; }

// ---------------------------------------------------------------- ① 주간 리스트 → 예상 출하
function readJstWeekly(wb) {
  const byCd = jstByCd(), byNm = jstByName(), items = new Map(), viaName = new Set();
  const find = (cd, nm) => byCd[up(cd)] || byNm[jstNmKey(nm)];   // fac|cd → {fac, cd, ..., air, airNeed, ship[], stock, bal}
  let ship = null, air = null;
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn);
    for (let h = 0; h < Math.min(15, rows.length); h++) {
      const hd = (rows[h] || []).map(up), cCd = hd.findIndex((c) => c === "ITEMCD");
      if (cCd < 0) continue;
      const etd = hd.map((c, i) => (c.startsWith("ETD") ? i : -1)).filter((i) => i >= 0), cPr = hd.indexOf("PURCHASEREQUEST");
      if (etd.length && (!ship || etd.length > ship.etd.length)) ship = { sn, rows, h, hd, cCd, etd };
      else if (cPr >= 0 && !air) air = { sn, rows, h, hd, cCd, cPr };
      break;
    }
  }
  if (!ship && !air) return null;
  const get = (fac, cd, j) => { const k = `${fac}|${up(cd)}`; if (!items.has(k)) { if (!byCd[up(cd)]) viaName.add(`${fac} ${cd} → ${j.code}`); items.set(k, { fac, ...j, cd, air: 0, airNeed: "", ship: [], stock: null, bal: null }); } return items.get(k); };
  const num = (r, i) => (i >= 0 && clean(r[i]) !== "" ? toNum(r[i]) : null);
  const etds = ship ? ship.etd.map((i) => clean(ship.rows[ship.h][i]).replace(/^ETD\s*/i, "")) : [];
  if (ship) {
    const { rows, h, hd, cCd } = ship, cFac = hd.indexOf("FAC"), cSt = hd.indexOf("STOCK"), cBal = hd.indexOf("BALANCE"), cNm = hd.findIndex((c) => c === "ITEMNM" || c === "PARTNAME");
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [], cd = clean(r[cCd]), j = cd && find(cd, cNm >= 0 ? r[cNm] : ""); if (!j) continue;
      const it = get(up(r[cFac]), cd, j); it.ship = ship.etd.map((c, k) => (it.ship[k] || 0) + toNum(r[c]));
      it.stock = num(r, cSt) ?? it.stock; it.bal = num(r, cBal) ?? it.bal;
    }
  }
  if (air) {
    const { rows, h, hd, cCd, cPr } = air, cFac = hd.indexOf("FAC"), cSt = hd.indexOf("STOCK"), cBal = hd.indexOf("BALANCE"), cNeed = hd.indexOf("NEEDETD"), cNm = hd.findIndex((c) => c === "PARTNAME" || c === "ITEMNM");
    for (let i = h + 1; i < rows.length; i++) {
      const r = rows[i] || [], cd = clean(r[cCd]), j = cd && find(cd, cNm >= 0 ? r[cNm] : ""); if (!j) continue;
      const q = toNum(String(r[cPr] ?? "").split(">>").pop()); if (q <= 0) continue;   // 600>>2,100 → 2,100
      const it = get(up(r[cFac]), cd, j); it.air += q; if (cNeed >= 0 && clean(r[cNeed])) it.airNeed = clean(r[cNeed]);
      if (it.stock == null) it.stock = num(r, cSt); if (it.bal == null) it.bal = num(r, cBal);
    }
  }
  return { etds, sheets: [ship && ship.sn, air && air.sn].filter(Boolean), items: [...items.values()], viaName: [...viaName] };
}

// 범위 h(선박 ETD 몇 주 치), 박스 방식 → 품목(M코드)별 예상 출하
function jstForecast(fc, h, mode) {
  const by = new Map();
  for (const it of fc.items) {
    const seq = [{ at: -1, q: it.air }, ...it.ship.slice(0, h).map((q, k) => ({ at: k, q }))];
    const stock = Math.max(0, it.stock || 0); let cum = 0, shortAt = null;
    for (const s of seq) { cum += s.q; if (shortAt == null && s.q > 0 && cum > stock) shortAt = s.at; }
    const need = Math.max(0, cum - stock);
    if (!by.has(it.code)) by.set(it.code, { ...it, cds: [], facs: [], air: 0, shipQ: 0, need: 0, stock: 0, bal: null, shortAt: null });
    const g = by.get(it.code);
    g.facs.push(it.fac); if (!g.cds.includes(it.cd)) g.cds.push(it.cd); g.cd = g.cds.join(" / "); g.air += it.air; g.shipQ += it.ship.slice(0, h).reduce((a, b) => a + b, 0); g.need += need; g.stock += stock;
    if (it.bal != null) g.bal = (g.bal || 0) + it.bal;
    if (shortAt != null && (g.shortAt == null || shortAt < g.shortAt)) g.shortAt = shortAt;
  }
  const ceilTo = (n, u) => Math.ceil(n / u) * u;
  const out = [...by.values()].map((g) => {
    let sug = g.need, unit = 0, note = "";
    if (g.need > 0) {
      const first = mode === "in" ? g.inb : g.out || g.inb, second = mode === "in" ? 0 : g.inb;
      if (!first) note = "박스 수량 모름";
      else {
        unit = first; sug = ceilTo(g.need, unit);
        if (g.bal != null && sug > g.bal && second && second !== first) { unit = second; sug = ceilTo(g.need, unit); }
        if (g.bal != null && sug > g.bal) { sug = Math.max(0, g.bal); note = g.bal < g.need ? `BALANCE ${fmtNum(g.bal) || 0}뿐 (필요보다 적음)` : "BALANCE까지만"; }
      }
    }
    return { ...g, sug, unit, boxes: unit ? sug / unit : null, note };
  });
  const atLabel = (a) => (a == null ? "" : a < 0 ? "AIR" : fc.etds[a] || "");
  out.forEach((g) => (g.shortLabel = atLabel(g.shortAt)));
  out.sort((a, b) => (a.shortAt ?? 99) - (b.shortAt ?? 99) || (a.nm || "").localeCompare(b.nm || ""));
  return out;
}

async function loadJstWeekly(f) {
  try {
    const fc = readJstWeekly(XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true }));
    if (!fc) { toast(`${f.name}: ITEM CD와 ETD(또는 Purchase request) 열이 있는 시트를 찾지 못했습니다`); return; }
    if (!fc.items.length) { toast(`${f.name}: 코드표에 있는 JST 품목이 없습니다`); return; }
    fc.file = f.name; JST.fc = fc;
    const sel = $("jstH"); sel.innerHTML = `<option value="0">AIR만</option>` + fc.etds.map((e, k) => `<option value="${k + 1}">AIR + ${k + 1}주 (~${esc(e)})</option>`).join("");
    sel.value = String(Math.min(1, fc.etds.length));
    $("jstFcBox").style.display = "";
    $("jstFacWrap").style.display = "none"; $("jstFacAuto").style.display = "";   // 공장은 주간 리스트에서 정하므로 고르지 않는다
    renderJst();
  } catch (e) { console.error(e); toast(`${f.name}: 읽지 못했습니다 (${e.message || e})`); }
}

// ---------------------------------------------------------------- ② 출하 리스트 붙여넣기
// 붙여넣은 글 → {date, rows:[{code, name, raw, qty, tbd}]}
function parseJstPaste(text) {
  const lines = String(text || "").replace(/\r/g, "").split("\n").map((l) => l.split("\t").map((c) => c.replace(/ /g, " ").trim()));
  const isCode = (c) => /^\d{7,9}$/.test(c);
  const recs = []; let cur = null, date = "";
  for (const cells of lines) {
    const nonEmpty = cells.filter(Boolean);
    if (!nonEmpty.length) continue;
    if (!date) { const d = nonEmpty.join(" ").match(/(20\d{2})[.\-/](\d{1,2})[.\-/](\d{1,2})/); if (d) date = `${d[1]}.${pad2(d[2])}.${pad2(d[3])}`; }
    const ci = cells.findIndex(isCode);
    if (ci >= 0) { cur = { code: cells[ci], cells: cells.slice(ci + 1).filter(Boolean) }; recs.push(cur); }
    else if (cur && cur.cells.length < 3) cur.cells.push(...nonEmpty);   // 칸마다 줄이 바뀌어 붙은 경우
  }
  return {
    date,
    rows: recs.map((r) => {
      const name = r.cells[0] || "";
      const raw = r.cells.slice(1).find((c) => /\d/.test(c)) || "";
      const m = raw.replace(/,/g, "").match(/\d+(\.\d+)?/);
      return { code: r.code, name, raw, qty: m ? Number(m[0]) : 0, tbd: !!raw && /[^\d,.\s]/.test(raw) };
    }),
  };
}

function jstVendor() { return (typeof matchAlias === "function" && matchAlias("JST")) || "JST"; }

function addJstPaste() {
  const { date, rows } = parseJstPaste($("jstPaste").value);
  if (!rows.length) { toast("JST CODE(8자리 숫자)로 시작하는 줄을 찾지 못했습니다. 메일의 표를 CODE부터 수량까지 복사해 붙여넣어 주세요."); return; }
  const map = jstCodes(), facSel = $("jstFac").value, miss = [], noCd = [], tbd = [], multi = [];
  const fcFac = {}, facMemo = store.get(LS_JST_FAC, {}), olds = [];
  if (JST.fc) for (const it of JST.fc.items) (fcFac[it.code] = fcFac[it.code] || []).push(it);   // JST CODE → 주간 리스트의 [{fac, cd}]
  const out = rows.map((r) => {
    const hit = map[jstKey(r.code)], inList = (fcFac[jstKey(r.code)] || []).filter((x) => x.fac);
    const cd = inList.length === 1 ? inList[0].cd : hit ? hit[0] : "";   // 리스트에 한 공장만 있으면 그 공장의 M코드
    if (!hit) miss.push(`${r.code} ${r.name}`); else if (!cd) noCd.push(`${r.code} ${hit[1] || r.name}`);
    if (r.tbd) tbd.push(`${r.code} ${r.name} (${r.raw})`);
    const fs = [...new Set(inList.map((x) => x.fac))];
    if (fs.length > 1) multi.push(`${hit[1]}: ${inList.map((x) => `${x.fac} ${x.cd}`).join(", ")}`);
    const k = jstKey(r.code), memo = facMemo[k], old = !!JST.fc && !fs.length;
    if (old) olds.push(`${hit ? hit[1] || r.name : r.name}${memo ? ` (지난번 고른 ${memo})` : ""}`);
    return { fac: fs.length === 1 ? fs[0] : (old && memo) || facSel, cd, maker: "JST", nm: hit ? hit[1] || r.name : r.name, req: r.qty, recv: r.tbd ? null : r.qty, jst: k, pick: !!JST.fc && fs.length !== 1, old };
  });
  JST.paste = rows;
  const vendor = jstVendor(), etd = date || ($("inDate").value || fmtDate(new Date())).replace(/-/g, ".");
  INB.items.push({ id: inbSeq++, file: "JST 출하 리스트(붙여넣기)", vendor, code: codeOf(vendor), etd, rows: out, open: true,
    note: [miss.length && `코드표에 없는 CODE ${miss.length}개: ${miss.join(", ")} → ITEM CD가 비어 있습니다`,
           noCd.length && `코드표에 M코드가 비어 있는 CODE: ${noCd.join(", ")}`,
           tbd.length && `수량 미정: ${tbd.join(", ")} → 입고수량 칸을 비워 두었습니다. 확정 수량을 적어 주세요`,
           multi.length && `주간 리스트에서 여러 공장에 있는 품목은 ${facSel}로 넣었습니다(맞는지 확인): ${multi.join(", ")}`,
           olds.length && `주간 리스트에 없는 품목(이전 발주분) ${olds.length}개: ${olds.join(", ")} → 그대로 입고합니다. 아래 표의 노란 공장 칸이 맞는지 확인하세요(고른 공장은 이 PC가 품목별로 기억)`].filter(Boolean) });
  const total = out.reduce((s, r) => s + (r.recv || 0), 0), tbdSum = out.filter((r) => r.recv == null).reduce((s, r) => s + r.req, 0);
  $("jstMsg").innerHTML = `<b>${out.length}줄</b> 넣음 · 확정 합계 ${fmtNum(total)}${tbdSum ? ` (미정 ${fmtNum(tbdSum)} 별도)` : ""} · 공장 ${JST.fc ? "주간 리스트 기준" : esc(facSel)} · 업체 ${esc(vendor)}${miss.length + noCd.length ? ` · <span class="warn">M코드 못 찾음 ${miss.length + noCd.length}</span>` : ""}${tbd.length ? ` · <span class="warn">미정 ${tbd.length}</span>` : ""} — 아래 목록에서 확인하고 받기`;
  renderInbound(); renderJst();
}

// ---------------------------------------------------------------- 대조 · 화면
function jstShipped() {   // 붙여넣은 리스트 → M코드별 {qty, tbd}
  const m = {}, map = jstCodes();
  for (const r of JST.paste || []) { const hit = map[jstKey(r.code)], k = jstKey(r.code); const o = (m[k] = m[k] || { qty: 0, tbd: false, code: k, cd: hit ? hit[0] : "", nm: hit ? hit[1] : r.name }); o.qty += r.qty; o.tbd = o.tbd || r.tbd; }
  return m;
}
function jstRows() {
  if (!JST.fc) return null;
  const h = +$("jstH").value, mode = $("jstBoxMode").value, fc = jstForecast(JST.fc, h, mode), sh = JST.paste ? jstShipped() : null;
  const rows = fc.filter((g) => g.need > 0 || (sh && sh[g.code]));
  const inList = new Set(JST.fc.items.map((it) => it.code));
  if (sh) for (const [k, s] of Object.entries(sh)) if (!rows.some((g) => g.code === k)) rows.push({ code: s.code, cd: s.cd, nm: s.nm, facs: [], air: 0, shipQ: 0, need: 0, stock: null, bal: null, sug: 0, shortLabel: inList.has(k) ? "" : "이전 발주", old: !inList.has(k), note: inList.has(k) ? "이번 범위에 수요 없음" : "주간 리스트에 없음 — 이전 발주분이면 그대로 입고" });
  if (sh) rows.forEach((g) => { const s = sh[g.code]; g.jst = s ? s.qty : 0; g.jstTbd = s ? s.tbd : false; g.diff = g.old ? 0 : g.jst - g.sug; });
  return { h, mode, rows, sh };
}
function jstBestH() {   // 붙여넣은 JST 리스트와 가장 가까운 범위
  if (!JST.fc || !JST.paste) return null;
  const sh = jstShipped(), mode = $("jstBoxMode").value; let best = null;
  for (let h = 0; h <= JST.fc.etds.length; h++) {
    const fc = jstForecast(JST.fc, h, mode), keys = new Set([...fc.filter((g) => g.need > 0).map((g) => g.code), ...Object.keys(sh)]);
    const inList = new Set(JST.fc.items.map((it) => it.code));
    let err = 0; for (const k of keys) { if (!inList.has(k)) continue; const g = fc.find((x) => x.code === k); err += Math.abs(((sh[k] || {}).qty || 0) - (g ? g.sug : 0)); }
    if (!best || err < best.err) best = { h, err };
  }
  return best;
}
function renderJst() {
  const box = $("jstFc"); if (!box) return;
  const R = jstRows();
  if (!R) { box.innerHTML = ""; return; }
  const { rows, sh } = R, fc = JST.fc;
  const tot = (k) => rows.reduce((s, g) => s + (g[k] || 0), 0);
  const best = jstBestH();
  const D = $("jstDetail") && $("jstDetail").checked, R_ = ' style="text-align:right"';
  const th = (t, r) => `<th${r ? R_ : ""}>${t}</th>`, td = (v, r) => `<td${r ? R_ : ""}>${v}</td>`;
  const head = [th("부족일정"), D && th("CODE"), D && th("ITEM CD"), th("ITEM NM"), th("Fac"), ...(D ? ["AIR", "선박", "STOCK", "BALANCE", "필요", "박스"].map((t) => th(t, 1)) : []), th("예상 출하", 1), sh && th("JST 출하", 1), sh && th("차이", 1), th("메모")].filter(Boolean);
  const line = (g) => [td(esc(g.shortLabel)), D && td(esc(g.code || "")), D && td(esc(g.cd)), td(esc(g.nm || "")), td(esc((g.facs || []).join("·"))),
    ...(D ? [fmtNum(g.air), fmtNum(g.shipQ), g.stock == null ? "" : fmtNum(g.stock) || 0, g.bal == null ? "-" : fmtNum(g.bal) || 0, fmtNum(g.need), g.unit ? `${fmtNum(g.unit)}×${g.boxes}` : ""].map((v) => td(v, 1)) : []),
    td(`<b>${fmtNum(g.sug)}</b>`, 1), sh && td(`${fmtNum(g.jst)}${g.jstTbd ? " (미정)" : ""}`, 1), sh && td(g.diff ? (g.diff > 0 ? "+" : "") + fmtNum(g.diff) : "", 1), `<td class="hint">${esc(g.note || "")}</td>`].filter(Boolean).join("");
  const nDiff = sh ? rows.filter((g) => g.diff).length : 0, nOld = rows.filter((g) => g.old).length;
  box.innerHTML = (best && best.h !== R.h ? `<div class="hint warn">붙여넣은 JST 출하와 가장 비슷한 범위: <b>${best.h ? `AIR + ${best.h}주 (~${esc(fc.etds[best.h - 1])})` : "AIR만"}</b> <button class="sm" id="btnJstBest">그 범위로 보기</button></div>` : "")
    + `<table class="intbl"><tr>${head.join("")}</tr>`
    + rows.map((g) => `<tr class="${sh && g.diff ? "chg" : g.old ? "old" : ""}">${line(g)}</tr>`).join("")
    + `<tr><th colspan="${D ? 4 : 2}">합계 ${rows.length}품목</th><th></th>${D ? `<th colspan="4"></th><th${R_}>${fmtNum(tot("need"))}</th><th></th>` : ""}<th${R_}>${fmtNum(tot("sug"))}</th>${sh ? `<th${R_}>${fmtNum(tot("jst"))}</th><th></th>` : ""}<th></th></tr></table>`
    + `<div class="hint">${sh ? (nDiff ? `노란 줄 ${nDiff}개 = 예상과 JST 출하가 다른 품목 (차이 + = JST가 더 보냄, − = 덜 보냄)` : "예상과 JST 출하가 모두 같습니다") + (nOld ? ` · 파란 줄 ${nOld}개 = 주간 리스트에 없는 이전 발주분(차이로 세지 않음)` : "") : "JST 메일 표를 위에 붙여넣고 「입고 목록에 넣기」를 누르면 JST 출하와 나란히 비교합니다."}</div>`
    + `<div class="hint">${esc(fc.file)} · JST 품목 ${fc.items.length}줄 · 선박 ETD ${esc(fc.etds.join(", ") || "없음")}${fc.viaName.length ? ` · 품명으로 찾은 줄 ${fc.viaName.length}개: ${esc(fc.viaName.join(", "))}` : ""}</div>`;
  const b = $("btnJstBest"); if (b) b.onclick = () => { $("jstH").value = String(best.h); renderJst(); };
}
function jstFcXlsx() {
  const R = jstRows(); if (!R) return;
  const { rows, sh } = R, hdr = ["부족일정", "CODE", "ITEM CD", "ITEM NM", "Fac", "AIR", "선박", "STOCK", "BALANCE", "필요", "박스 단위", "박스 수", "예상 출하", ...(sh ? ["JST 출하", "차이"] : []), "메모"];
  const font = { name: "맑은 고딕", sz: 10 }, bd = { top: { style: "thin" }, bottom: { style: "thin" }, left: { style: "thin" }, right: { style: "thin" } };
  const S = (v, o = {}) => ({ t: typeof v === "number" ? "n" : "s", v: v == null ? "" : v, z: typeof v === "number" ? "#,##0" : undefined, s: { font: { ...font, bold: !!o.b }, border: bd, alignment: { horizontal: o.al || (typeof v === "number" ? "right" : "left") }, ...(o.bg ? { fill: { patternType: "solid", fgColor: { rgb: o.bg } } } : {}) } });
  const aoa = [hdr.map((x) => S(x, { b: true, al: "center", bg: "DDEBF7" }))];
  for (const g of rows) {
    const bg = sh && g.diff ? "FFF2CC" : undefined, n = (v) => (v == null || v === "" ? "" : v);
    aoa.push([g.shortLabel, g.code || "", g.cd, g.nm || "", (g.facs || []).join("·"), n(g.air || ""), n(g.shipQ || ""), n(g.stock), n(g.bal), n(g.need || ""), n(g.unit || ""), n(g.boxes), g.sug, ...(sh ? [g.jst, g.diff || ""] : []), g.note || ""].map((v, i) => S(v, { bg, b: i === 12 })));
  }
  const ws = XLSX.utils.aoa_to_sheet(aoa); ws["!cols"] = [12, 10, 13, 34, 6, 9, 9, 9, 9, 9, 8, 7, 11, ...(sh ? [10, 9] : []), 24].map((w) => ({ wch: w }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "JST 예상 출하");
  const d = parseISO($("inDate").value || fmtDate(new Date()));
  download(new Blob([XLSX.write(wb, { type: "array", bookType: "xlsx" })]), `${pad2(d.getMonth() + 1)}${pad2(d.getDate())} JST 예상출하.xlsx`);
}

// ---------------------------------------------------------------- 코드표 바꾸기
async function loadJstCodeFile(f) {
  try {
    const wb = XLSX.read(await f.arrayBuffer(), { type: "array" }), map = {};
    for (const sn of wb.SheetNames) {
      const rows = sheetRows(wb, sn);
      for (let h = 0; h < Math.min(10, rows.length); h++) {
        const hd = (rows[h] || []).map(up), cCd = hd.indexOf("ITEMCD"), cCode = hd.indexOf("CODE"), cNm = hd.indexOf("ITEMNM"), cOut = hd.indexOf("OUTBOX"), cIn = hd.indexOf("INBOX");
        if (cCode < 0 || cCd < 0) continue;
        for (let i = h + 1; i < rows.length; i++) {
          const r = rows[i] || [], k = jstKey(r[cCode]); if (!k) continue;
          map[k] = [jstKey(r[cCd]), clean(r[cNm]).replace(/\s+/g, " "), cOut >= 0 ? toNum(clean(r[cOut]).replace(/\s/g, "")) : 0, cIn >= 0 ? toNum(clean(r[cIn]).replace(/\s/g, "")) : 0];
        }
        break;
      }
      if (Object.keys(map).length) break;
    }
    if (!Object.keys(map).length) { toast(`${f.name}: ITEM CD / CODE 열을 찾지 못했습니다`); return; }
    store.set(LS_JST, { name: f.name, at: fmtDate(new Date()), map });
    toast(`JST 코드표 ${Object.keys(map).length}개를 이 PC에 저장했습니다`);
  } catch (e) { console.error(e); toast(`${f.name}: 읽지 못했습니다 (${e.message || e})`); }
  jstInfo(); renderJst();
}
function jstInfo() {
  const saved = store.get(LS_JST, null);
  $("jstCodeInfo").textContent = saved && saved.map ? `코드표: ${saved.name} (${saved.at}, ${Object.keys(saved.map).length}개 · 이 PC에 저장됨)` : `코드표: 기본 (${Object.keys(JST_CODES).length}개)`;
  $("btnJstReset").style.display = saved ? "" : "none";
}
function bindJst() {
  $("btnJstAdd").onclick = addJstPaste;
  $("btnJstClear").onclick = () => { $("jstPaste").value = ""; $("jstMsg").textContent = ""; JST.paste = null; renderJst(); };
  $("jstCodeFile").addEventListener("change", (e) => { const f = e.target.files[0]; if (f) loadJstCodeFile(f); e.target.value = ""; });
  $("btnJstCode").onclick = () => $("jstCodeFile").click();
  $("btnJstReset").onclick = () => { try { localStorage.removeItem(LS_JST); } catch {} jstInfo(); renderJst(); toast("기본 JST 코드표로 돌아갔습니다"); };
  $("jstWeekly").addEventListener("change", (e) => { const f = e.target.files[0]; if (f) { $("jstWeeklyName").textContent = f.name; loadJstWeekly(f); } e.target.value = ""; });
  $("btnJstWeekly").onclick = () => $("jstWeekly").click();
  $("jstH").addEventListener("change", renderJst); $("jstBoxMode").addEventListener("change", renderJst); $("jstDetail").addEventListener("change", renderJst);
  $("btnJstFcXlsx").onclick = jstFcXlsx;
  jstInfo();
}
