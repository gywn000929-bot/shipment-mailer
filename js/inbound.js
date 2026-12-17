/* 입고 파일 만들기: 업체가 입고수량을 적어 보낸 엑셀(또는 주간 리스트) → 전산에 올리는 엑셀 ("1118 태양기전.xlsx" 모양)
   규칙 (실제 파일로 확인)
   - 표의 모든 품목 줄(이번 주 요청 0인 줄 포함), 원래 순서대로
   - Fac → 수주처 코드 (설정 "공장코드": F1=1010, F2=1060, F5=1150)
   - 열: 수주처 코드 | ITEM CD | MAKER | 업체코드 | ITEM NM | 요청 수량(첫 ETD) | 입고수량 */
"use strict";
const LS_CODES = "mailmaker_vendor_codes";
const VCOLS = ["업체", "거래처명(매칭)", "거래처명", "거래처", "VENDER", "VENDOR"].map((s) => s.replace(/\s+/g, "").toUpperCase());
const INB = { items: [] };   // {id, file, vendor, code, etd, rows:[{fac, cd, maker, nm, req, recv}], open}
let inbSeq = 1;
const up = (s) => clean(s).replace(/\s+/g, "").toUpperCase();

function codeOf(vendor) {
  const saved = store.get(LS_CODES, {});
  return (CONFIG.vendors[vendor] && CONFIG.vendors[vendor].code) || saved[vendor] || "";
}
function vendorFromFileName(name) {   // 파일 이름에 들어 있는 업체 이름(별칭 포함, 가장 긴 것)
  const key = normName(name.replace(/\.[^.]+$/, "")); let best = null;
  for (const [a, v] of Object.entries(CONFIG.aliasMap)) if (a.length >= 2 && key.includes(a) && (!best || a.length > best[0].length)) best = [a, v];
  return best ? best[1] : "";
}

// ---------------------------------------------------------------- 파일 읽기
function readInbound(fileName, wb) {
  let pick = null;
  for (const sn of wb.SheetNames) {
    const rows = sheetRows(wb, sn);
    for (let h = 0; h < Math.min(15, rows.length); h++) {
      const hd = (rows[h] || []).map(up), cCd = hd.indexOf("ITEMCD"), cMk = hd.indexOf("MAKER"), cEtd = hd.findIndex((c) => c.startsWith("ETD"));
      if (cCd < 0 || cMk < 0 || cEtd < 0) continue;
      const cand = { sn, rows, h, hd, cCd, cMk, cEtd, cV: hd.findIndex((c) => VCOLS.includes(c)), nEtd: hd.filter((c) => c.startsWith("ETD")).length };
      if (!pick || (cand.cV >= 0 && pick.cV < 0) || ((cand.cV >= 0) === (pick.cV >= 0) && cand.nEtd > pick.nEtd)) pick = cand;
      break;
    }
  }
  if (!pick) return [];
  const { rows, h, hd, cCd, cMk, cEtd, cV } = pick, cFac = hd.findIndex((c) => c === "FAC"), cNm = hd.findIndex((c) => c === "ITEMNM" || c === "PARTNAME"), cRecv = hd.indexOf("입고수량");
  const etd = clean(rows[h][cEtd]), groups = new Map();
  for (let i = h + 1; i < rows.length; i++) {
    const r = rows[i] || [], cd = clean(r[cCd]), req = toNum(r[cEtd]);
    if (!cd) continue;   // 요청 0인 줄도 넣는다(업체가 0도 적어 보냄)
    const vendor = cV >= 0 ? matchAlias(clean(r[cV])) || "(거래처 없음)" : "";
    const rv = cRecv >= 0 ? r[cRecv] : null;
    if (!groups.has(vendor)) groups.set(vendor, []);
    groups.get(vendor).push({ fac: up(r[cFac]), cd, maker: clean(r[cMk]), nm: clean(r[cNm]), req, recv: rv == null || clean(rv) === "" ? null : toNum(rv) });
  }
  const out = [];
  for (const [v, rws] of groups) {
    const vendor = v || vendorFromFileName(fileName);
    out.push({ id: inbSeq++, file: fileName, vendor, code: vendor ? codeOf(vendor) : "", etd, rows: rws, open: cV < 0 });
  }
  return out;
}
async function addInboundFiles(files) {
  for (const f of files) {
    try {
      const got = readInbound(f.name, XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true }));
      if (!got.length) { toast(`${f.name}: Fac / ITEM CD / MAKER / ETD 열이 있는 표를 찾지 못했습니다`); continue; }
      INB.items.push(...got);
    } catch (e) { console.error(e); toast(`${f.name}: 읽지 못했습니다 (${e.message || e})`); }
  }
  renderInbound();
}

// ---------------------------------------------------------------- 전산 올리는 엑셀
function inboundBytes(it) { return inboundXlsx(it.etd, it.code, it.rows); }
function inboundName(it) { const d = $("inDate").value ? parseISO($("inDate").value) : new Date(); return safeName(`${pad2(d.getMonth() + 1)}${pad2(d.getDate())} ${it.vendor || "업체미정"}.xlsx`); }
const itemProblems = (it) => [!it.vendor && "업체를 골라 주세요", it.rows.some((r) => !r.cd) && "ITEM CD가 빈 줄이 있습니다", !it.code && "업체코드가 없습니다", it.rows.some((r) => !facCodes()[r.fac]) && "공장 코드를 모르는 줄이 있습니다", it.rows.every((r) => r.recv == null) && "입고수량이 모두 비어 있습니다"].filter(Boolean);

// ---------------------------------------------------------------- 회신 추적에 반영
// 계장님 화면 「💬 회신 추적」(gj/replies.html)과 같은 사이트·같은 PC 저장소를 쓴다.
// 입고수량이 하나라도 적힌 업체 → 요청 수량을 다 채웠으면 "회신 받음", 모자란 줄이 있으면 "일부 불가", 전부 0/빈칸이면 "전체 불가".
// 빈 입고수량 칸 = 안 들어온 품목(사용법 3번)으로 본다. 사람이 회신 추적 화면에서 직접 고른 상태는 덮어쓰지 않는다.
const RP_KEY = "gj_replies_v1", RP_ST = ["회신 대기", "회신 받음", "일부 불가", "전체 불가", "전화로 확인"];
function inbWeek() { const d = $("inDate").value ? parseISO($("inDate").value) : new Date(); return fmtDate(addDays(d, -((d.getDay() + 6) % 7))); }
function replyOf(it) {
  const want = it.rows.filter((r) => r.req > 0), short = want.filter((r) => (r.recv ?? 0) < r.req);
  const s = !short.length ? 1 : short.length === want.length && short.every((r) => !r.recv) ? 3 : 2;
  const no = short.slice(0, 8).map((r) => `${r.nm || r.cd} ${fmtNum(r.recv ?? 0)}/${fmtNum(r.req)}`).join(", ") + (short.length > 8 ? ` 외 ${short.length - 8}건` : "");
  return { s, no: s === 1 ? "" : no };
}
function syncReplies() {
  const got = INB.items.filter((it) => it.vendor && it.vendor !== "(거래처 없음)" && it.rows.some((r) => r.recv != null));
  INB.synced = [];
  saveTrack(got);
  if (!got.length) return;
  const D = store.get(RP_KEY, {}), wk = inbWeek(), W = D[wk] || (D[wk] = { rows: [] });
  for (const it of got) {
    let row = W.rows.find((r) => r.v === it.vendor);
    if (row && !row.auto && row.s !== 0) { INB.synced.push({ v: it.vendor, kept: RP_ST[row.s] }); continue; }   // 사람이 고른 상태는 그대로
    if (!row) { row = { v: it.vendor, s: 0, no: "", eta: "", memo: "", kind: "" }; W.rows.push(row); }
    Object.assign(row, replyOf(it), { auto: true });
    INB.synced.push({ v: it.vendor, s: RP_ST[row.s] });
  }
  store.set(RP_KEY, D);
}
/* 요청·회신·입고 대조(gj/track.html)용: 회신 수량이 있는 업체 파일을 주별로 남긴다. 화면을 비워도 지우지 않는다(최근 8주만 둠) */
const TRK_KEY = "gj_track_v1";
function saveTrack(got) {
  if (!got.length) return;
  const D = store.get(TRK_KEY, {}), wk = inbWeek(), W = D[wk] || (D[wk] = { items: {} });
  for (const it of got) W.items[`${it.vendor}|${it.etd || ""}`] = { v: it.vendor, etd: it.etd || "", file: it.file, at: new Date().toISOString(),
    rows: it.rows.map((r) => ({ fac: r.fac, cd: r.cd, maker: r.maker, nm: r.nm, req: r.req, recv: r.recv })) };
  const ks = Object.keys(D).sort(); while (ks.length > 8) delete D[ks.shift()];
  store.set(TRK_KEY, D);
}
function syncInfo() {
  const a = INB.synced || []; if (!a.length) return "";
  const done = a.filter((x) => x.s), kept = a.filter((x) => x.kept);
  return `<div class="hint">💬 회신 추적(${esc(weekLabel(parseISO(inbWeek())).join("월 "))}주)에 반영: ${done.map((x) => `${esc(x.v)} <b>${esc(x.s)}</b>`).join(", ") || "없음"}${kept.length ? ` · 직접 고른 상태라 그대로 둠: ${kept.map((x) => `${esc(x.v)}(${esc(x.kept)})`).join(", ")}` : ""}</div>`;
}

// ---------------------------------------------------------------- 화면
function renderInbound() {
  syncReplies();
  const box = $("inItems"); box.innerHTML = "";
  $("inTop").style.display = INB.items.length ? "" : "none";
  $("inCount").textContent = INB.items.length ? `업체 ${INB.items.length}곳` : "";
  $("inSync").innerHTML = syncInfo();
  const opts = (sel) => ['<option value="">(업체 고르기)</option>', ...CONFIG.order.map((n) => `<option ${n === sel ? "selected" : ""}>${esc(n)}</option>`), sel && !CONFIG.order.includes(sel) ? `<option selected>${esc(sel)}</option>` : ""].join("");
  for (const it of INB.items) {
    const d = document.createElement("div"); d.className = "mail"; d.dataset.id = it.id;
    const diff = it.rows.filter((r) => r.recv != null && r.recv !== r.req).length, empty = it.rows.filter((r) => r.recv == null).length, prob = itemProblems(it);
    d.innerHTML = `<div class="mh"><select data-act="vendor">${opts(it.vendor)}</select><label class="hint">업체코드 <input type="text" data-act="code" value="${esc(it.code)}" style="width:70px"></label>
       <span class="subj">${esc(it.file)} · ${esc(it.etd)} · ${it.rows.length}줄${diff ? ` · <b class="warn">요청과 다른 줄 ${diff}</b>` : ""}${empty ? ` · 빈칸 ${empty}` : ""}</span>
       <button class="sm" data-act="fill" title="입고수량이 빈 줄을 요청 수량으로 채웁니다">빈칸을 요청 수량대로</button><button class="sm" data-act="toggle">${it.open ? "접기" : "수량 보기·고치기"}</button><button class="sm pri" data-act="dl">📥 받기</button><button class="sm" data-act="del" title="목록에서 빼기">✕</button></div>
       ${prob.length ? `<div class="meta"><span class="warn">⚠ ${esc(prob.join(" · "))}</span></div>` : ""}${(it.note || []).map((n) => `<div class="meta"><span class="warn">⚠ ${esc(n)}</span></div>`).join("")}
       ${it.open ? `<table class="intbl"><tr><th>Fac</th><th>ITEM CD</th><th>MAKER</th><th>ITEM NM</th><th style="text-align:right">요청</th><th>입고수량</th></tr>${it.rows.map((r, i) => `<tr class="${r.recv != null && r.recv !== r.req ? "chg" : ""}"><td>${r.pick ? `<select data-fac="${i}" class="facPick" title="주간 리스트에서 공장을 정하지 못한 품목 — 맞는 공장을 고르세요">${[...new Set([...Object.keys(facCodes()), r.fac])].map((f) => `<option ${f === r.fac ? "selected" : ""}>${esc(f)}</option>`).join("")}</select>` : esc(r.fac)}</td><td>${esc(r.cd)}</td><td>${esc(r.maker)}</td><td>${esc(r.nm)}${r.old ? ' <span class="tag">이전 발주분</span>' : ""}</td><td style="text-align:right">${fmtNum(r.req)}</td><td><input type="text" data-row="${i}" value="${r.recv == null ? "" : r.recv}" style="width:110px;text-align:right"></td></tr>`).join("")}</table>` : ""}`;
    box.appendChild(d);
  }
}
function bindInbound() {
  bindDrop("dropIn", "inFiles", "inName");
  $("inFiles").addEventListener("change", () => addInboundFiles([...$("inFiles").files]));
  $("inDate").value = fmtDate(new Date());
  $("inDate").addEventListener("change", renderInbound);
  const find = (el) => INB.items.find((x) => x.id === +el.closest(".mail").dataset.id);
  $("inItems").addEventListener("change", (e) => {
    const t = e.target, it = find(t); if (!it) return;
    if (t.dataset.act === "vendor") { it.vendor = t.value; it.code = codeOf(it.vendor); renderInbound(); }
    else if (t.dataset.act === "code") { it.code = t.value.trim(); if (it.vendor && it.code && !(CONFIG.vendors[it.vendor] || {}).code) { const s = store.get(LS_CODES, {}); s[it.vendor] = it.code; store.set(LS_CODES, s); } renderInbound(); }
    else if (t.dataset.fac != null) { const r = it.rows[+t.dataset.fac]; r.fac = t.value; if (r.jst && r.old && typeof LS_JST_FAC !== "undefined") { const m = store.get(LS_JST_FAC, {}); m[r.jst] = r.fac; store.set(LS_JST_FAC, m); } renderInbound(); }
    else if (t.dataset.row != null) { const r = it.rows[+t.dataset.row], v = t.value.replace(/,/g, "").trim(); r.recv = v === "" ? null : toNum(v); t.closest("tr").classList.toggle("chg", r.recv != null && r.recv !== r.req); syncReplies(); $("inSync").innerHTML = syncInfo(); }
  });
  $("inItems").addEventListener("click", (e) => {
    const b = e.target.closest("button"); if (!b) return; const it = find(b), act = b.dataset.act;
    if (act === "fill") { it.rows.forEach((r) => { if (r.recv == null) r.recv = r.req; }); renderInbound(); }
    else if (act === "toggle") { it.open = !it.open; renderInbound(); }
    else if (act === "del") { INB.items = INB.items.filter((x) => x !== it); renderInbound(); }
    else if (act === "dl") { const p = itemProblems(it); if (p.length && !confirm(`${it.vendor || it.file}: ${p.join(", ")}\n그래도 받을까요?`)) return; download(new Blob([inboundBytes(it)]), inboundName(it)); if (typeof workLog === "function") workLog("inbound", it.vendor || it.file, `${it.vendor || it.file} 입고 파일 (${it.rows.length}줄)`); }
  });
  $("btnInFillAll").onclick = () => { INB.items.forEach((it) => it.rows.forEach((r) => { if (r.recv == null) r.recv = r.req; })); renderInbound(); toast("입고수량이 빈 줄을 모두 요청 수량으로 채웠습니다. 실제와 다른 줄은 고쳐 주세요."); };
  $("btnInClear").onclick = () => { INB.items = []; $("inFiles").value = ""; $("inName").textContent = "아직 없음"; $("dropIn").classList.remove("has"); renderInbound(); };
  $("btnInZip").onclick = async () => {
    const bad = INB.items.filter((it) => itemProblems(it).length);
    if (bad.length && !confirm(`확인이 필요한 업체가 ${bad.length}곳 있습니다:\n${bad.map((it) => " - " + (it.vendor || it.file) + ": " + itemProblems(it).join(", ")).join("\n")}\n\n그래도 전부 받을까요?`)) return;
    const zip = new JSZip(), used = new Set();
    for (const it of INB.items) { let n = inboundName(it), k = 2; while (used.has(n)) n = inboundName(it).replace(/\.xlsx$/, ` (${k++}).xlsx`); used.add(n); zip.file(n, inboundBytes(it)); }
    const d = parseISO($("inDate").value || fmtDate(new Date()));
    download(await zip.generateAsync({ type: "blob" }), `입고파일_${pad2(d.getMonth() + 1)}${pad2(d.getDate())}.zip`);
    if (typeof workLog === "function") INB.items.forEach((it) => workLog("inbound", it.vendor || it.file, `${it.vendor || it.file} 입고 파일 (${it.rows.length}줄)`));
  };
  if (typeof bindJst === "function") bindJst();
  if (typeof bindPaste === "function") bindPaste();   // 메일 본문 표 붙여넣기 (inbound_paste.js)
  renderInbound();
}
async function initInbound() {
  const q = new URLSearchParams(location.search).get("who"); let last = null; try { last = localStorage.getItem("mailmaker_cfg"); } catch {}
  const name = q === "kim" ? "config_kim.xlsx" : q === "nam" ? "config.xlsx" : last && /^config.*\.xlsx$/.test(last) ? last : "config.xlsx";
  try {
    const res = await fetch(name, { cache: "no-store" }); if (!res.ok) throw new Error(`${name} 을(를) 불러오지 못했습니다 (${res.status})`);
    CONFIG = parseConfig(XLSX.read(await res.arrayBuffer(), { type: "array", cellDates: true }), name); CONFIG_NAME = name;
    $("inCfg").textContent = `업체 ${CONFIG.order.length}곳 · 업체코드가 있는 업체 ${CONFIG.order.filter((n) => CONFIG.vendors[n].code).length}곳`;
  } catch (e) { console.error(e); $("inCfg").textContent = "설정을 못 읽음: " + (e.message || e); return; }
  bindInbound();
}
