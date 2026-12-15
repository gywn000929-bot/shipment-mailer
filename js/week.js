/* 주차 데이터 한 벌 (week.html · 각 화면 공통)
   한 주에 쓰는 파일(주간 리스트, REMAIN, 주문서, 업체 회신, KET 출하내역, 전산 입고·출고, 인보이스, 필증)을
   이 PC 브라우저 저장소(IndexedDB)에 주차별로 모아 둔다. 어디에도 보내지 않는다.
   - 각 화면: 파일 칸에 파일을 넣으면 그 주차에 저절로 저장한다(화면의 원래 동작은 그대로).
   - 각 화면: 그 주차에 저장된 파일이 있으면 칸 안에 "📂 이번 주 파일 넣기" 단추가 나온다. 누르면 그 파일을 칸에 넣은 것과 똑같이 동작한다.
   - 메일 작성기(index.html)는 계장님 기본 화면이라 모양을 바꾸지 않는다: 계장님 화면(html.me 없음)에서는 단추를 숨기고 저장만 한다.
   core.js 뒤에 불러온다. 키 이름(DB 이름·store 이름)을 바꾸지 않는다. */
"use strict";
const WK_DB = "daea_week_v1", WK_ST = "files", WK_KEEP = 16;   // 최근 16주만 보관
const WK_CUR_LS = "week_cur_v1";
const WK_ROLES = {
  request: { icon: "📨", label: "태국 요청 파일", desc: "F1·F2·F5 선박 요청, 에어 리포트, Balance·Stock" },
  list: { icon: "📋", label: "주간 리스트", desc: "선박 및 에어리스트 엑셀 (리스트 만들기에서 받은 것)" },
  remain: { icon: "✈", label: "REMAIN 엑셀", desc: "수요일 REMAIN · 금요일 에어" },
  order: { icon: "📄", label: "주문서 PDF", desc: "ERP 주문서 (업체별 주문서 메일)" },
  reply: { icon: "📥", label: "업체 회신", desc: "업체가 입고수량을 적어 보낸 엑셀" },
  ketShip: { icon: "📦", label: "KET 출하내역", desc: "rpa1@ket.com 메일 첨부 (대아홀딩스 주식회사_YYYYMMDD.xlsx)" },
  inbound: { icon: "🏭", label: "전산 입고 내역", desc: "전산에서 받은 입고 엑셀 (예: 금주 입고.xls)" },
  outbound: { icon: "🚢", label: "전산 출고 내역", desc: "선박·에어 출고 .xls" },
  invoice: { icon: "🧾", label: "인보이스", desc: "태국으로 보내는 인보이스 엑셀" },
  permit: { icon: "🛃", label: "수출필증", desc: "관세사가 보낸 필증·면장 PDF" },
};
// 화면별 파일 칸 → 역할. zone: 단추를 넣을 칸(없으면 칸 다음), multi: 여러 파일을 한꺼번에 받는 칸
const WK_PAGES = {
  "index.html": [
    { inp: "ship", zone: "dropShip", role: "list" }, { inp: "remainFile", zone: "dropRemain", role: "remain" },
    { inp: "pdf", zone: "dropPdf", role: "order", multi: true }, { inp: "ordList", zone: "dropOrdList", role: "list" },
    { inp: "intFile", zone: "dropInt", role: "list" },
  ],
  "list.html": [{ inp: "bdFiles", zone: "dropBuild", role: "request", multi: true }],
  "inbound.html": [{ inp: "inFiles", zone: "dropIn", role: "reply", multi: true, listToo: true }, { inp: "jstWeekly", after: "btnJstWeekly", role: "list" }],
  "ket.html": [{ inp: "rpaFiles", zone: "dropRpa", role: "ketShip", multi: true }],
  "ket-check.html": [{ inp: "cmpShipFiles", zone: "dropCmpShip", role: "ketShip", multi: true }, { inp: "cmpInFiles", zone: "dropCmpIn", role: "inbound", multi: true }],
  "invoice.html": [{ inp: "invFile", zone: "dropInv", role: "invoice" }, { inp: "rcvFile", zone: "dropRcv", role: "inbound" }],
  "chulgo.html": [{ inp: "cgOut", zone: "dropOut", role: "outbound", multi: true }, { inp: "cgAir", zone: "dropAir", role: "list", multi: true }],
};

// ---------------------------------------------------------------- 주차 계산 (ISO 주: 월요일 시작, "2026-W51")
function wkKey(d = new Date()) {
  const t = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const thu = new Date(t); thu.setDate(t.getDate() + 3 - ((t.getDay() + 6) % 7));   // 그 주 목요일
  const y = thu.getFullYear(), jan4 = new Date(y, 0, 4);
  const w = 1 + Math.round(((thu - jan4) / 864e5 - 3 + ((jan4.getDay() + 6) % 7)) / 7);
  return `${y}-W${String(w).padStart(2, "0")}`;
}
function wkMonday(key) {
  const m = String(key).match(/^(\d{4})-W(\d{2})$/); if (!m) return null;
  const jan4 = new Date(+m[1], 0, 4), mon1 = new Date(jan4); mon1.setDate(jan4.getDate() - ((jan4.getDay() + 6) % 7));
  const d = new Date(mon1); d.setDate(mon1.getDate() + (+m[2] - 1) * 7); return d;
}
function wkShift(key, n) { const d = wkMonday(key); d.setDate(d.getDate() + n * 7); return wkKey(d); }
function wkRange(key) {
  const a = wkMonday(key); if (!a) return key;
  const b = new Date(a); b.setDate(a.getDate() + 6);
  return `${a.getMonth() + 1}/${a.getDate()}(월)~${b.getMonth() + 1}/${b.getDate()}(일)`;
}
function wkLabel(key) { const m = String(key).match(/W(\d+)$/); return m ? `${+m[1]}주차` : key; }
// 고른 주차는 그날만 기억한다(다음 날 열면 다시 이번 주)
function wkCur() {
  const today = fmtDate(new Date()), s = store.get(WK_CUR_LS, null);
  return s && s.day === today && /^\d{4}-W\d{2}$/.test(s.week) ? s.week : wkKey();
}
function wkSetCur(week) { store.set(WK_CUR_LS, { week, day: fmtDate(new Date()) }); document.dispatchEvent(new CustomEvent("wk:cur", { detail: week })); }

// ---------------------------------------------------------------- 저장소 (IndexedDB)
let wkDbP = null;
function wkDb() {
  if (wkDbP) return wkDbP;
  wkDbP = new Promise((ok, no) => {
    if (!window.indexedDB) return no(new Error("이 브라우저는 저장소를 쓸 수 없습니다"));
    const r = indexedDB.open(WK_DB, 1);
    r.onupgradeneeded = () => { const s = r.result.createObjectStore(WK_ST, { keyPath: "id" }); s.createIndex("week", "week"); };
    r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error);
  });
  return wkDbP;
}
function wkTx(mode, fn) {
  return wkDb().then((db) => new Promise((ok, no) => {
    const tx = db.transaction(WK_ST, mode), st = tx.objectStore(WK_ST); let out;
    const r = fn(st); if (r) r.onsuccess = () => { out = r.result; };
    tx.oncomplete = () => ok(out); tx.onerror = () => no(tx.error); tx.onabort = () => no(tx.error);
  }));
}
// file: File 또는 {name, type, bytes(Uint8Array|ArrayBuffer)}. 같은 주·역할·이름이면 바꿔 넣는다.
async function wkPut(week, role, file, from) {
  const buf = file instanceof Blob ? await file.arrayBuffer() : file.bytes;   // File에도 bytes()가 있는 브라우저가 있어 Blob인지 먼저 본다
  const data = ArrayBuffer.isView(buf) ? buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) : buf;   // Uint8Array면 그 부분만, ArrayBuffer면 그대로
  const rec = { id: `${week}|${role}|${file.name}`, week, role, name: file.name, type: file.type || "", size: data.byteLength, at: new Date().toISOString(), from: from || "", data };
  await wkTx("readwrite", (st) => st.put(rec));
  document.dispatchEvent(new CustomEvent("wk:changed", { detail: { week, role } }));
  wkPrune();
  return rec;
}
function wkList(week) { return wkTx("readonly", (st) => st.index("week").getAll(week)).then((a) => (a || []).sort((x, y) => (x.at < y.at ? 1 : -1))); }
function wkAll() { return wkTx("readonly", (st) => st.getAll()).then((a) => a || []); }
async function wkDel(id) { await wkTx("readwrite", (st) => st.delete(id)); document.dispatchEvent(new CustomEvent("wk:changed", { detail: {} })); }
async function wkWeeks() {   // [{week, n, size}] 최신 주 먼저
  const m = {};
  for (const r of await wkAll()) { const x = m[r.week] || (m[r.week] = { week: r.week, n: 0, size: 0 }); x.n++; x.size += r.size || 0; }
  return Object.values(m).sort((a, b) => (a.week < b.week ? 1 : -1));
}
let wkPruned = false;
async function wkPrune() {   // 오래된 주 정리(한 번 연 동안 한 번만)
  if (wkPruned) return; wkPruned = true;
  try {
    const ws = await wkWeeks(), old = new Set(ws.slice(WK_KEEP).map((w) => w.week)); if (!old.size) return;
    const ids = (await wkAll()).filter((r) => old.has(r.week)).map((r) => r.id);
    await wkTx("readwrite", (st) => { ids.forEach((id) => st.delete(id)); return null; });
  } catch (e) { console.error(e); }
}
const wkFile = (r) => new File([r.data], r.name, { type: r.type || "" });
const wkSize = (n) => (n >= 1048576 ? (n / 1048576).toFixed(1) + "MB" : Math.max(1, Math.round(n / 1024)) + "KB");

// ---------------------------------------------------------------- 묶음 받기 · 불러오기 (다른 PC로 옮길 때. 파일 하나)
async function wkExport(week) {
  const rs = await wkList(week);
  const b64 = (buf) => { const u = new Uint8Array(buf); let s = ""; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); };
  const o = { kind: "daea-week", v: 1, week, at: new Date().toISOString(), files: rs.map((r) => ({ role: r.role, name: r.name, type: r.type, at: r.at, from: r.from, b64: b64(r.data) })) };
  return new Blob([JSON.stringify(o)], { type: "application/json" });
}
async function wkImport(file) {
  const o = JSON.parse(await file.text());
  if (!o || o.kind !== "daea-week" || !Array.isArray(o.files)) throw new Error("주차 묶음 파일이 아닙니다");
  for (const f of o.files) {
    if (!WK_ROLES[f.role]) continue;
    const s = atob(f.b64), u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i);
    await wkPut(o.week, f.role, { name: f.name, type: f.type, bytes: u }, f.from || "묶음");
  }
  return { week: o.week, n: o.files.length };
}

// ---------------------------------------------------------------- 각 화면에 붙이기
const wkPage = () => (location.pathname.split("/").pop() || "index.html").toLowerCase();
let wkInjecting = false;
// 저장할 역할: 칸의 역할. 단, 리스트도 받는 칸(listToo)에 이름에 "리스트"가 든 파일을 넣으면 주간 리스트로 둔다
const wkRoleOf = (spec, f) => (spec.listToo && /리스트/.test(f.name) ? "list" : spec.role);
function wkSaveFiles(spec, files) {
  if (wkInjecting || !files || !files.length) return;
  const week = wkCur();
  Promise.all(files.map((f) => wkPut(week, wkRoleOf(spec, f), f, wkPage()))).then(() => wkChips()).catch((e) => console.error("주차 저장 실패", e));
}
function wkInject(spec, role, recs) {
  const inp = $(spec.inp); if (!inp || !recs.length) return;
  const dt = new DataTransfer(); (spec.multi ? recs : recs.slice(0, 1)).forEach((r) => dt.items.add(wkFile(r)));
  wkInjecting = true;
  try { inp.files = dt.files; inp.dispatchEvent(new Event("change", { bubbles: true })); } finally { wkInjecting = false; }
  toast(`${wkLabel(wkCur())} ${WK_ROLES[role].label} ${dt.files.length}개를 넣었습니다`);
}
async function wkChips() {
  const specs = WK_PAGES[wkPage()]; if (!specs) return;
  let rs = []; try { rs = await wkList(wkCur()); } catch (e) { return; }
  for (const sp of specs) {
    const anchor = $(sp.zone || sp.after); if (!anchor) continue;
    let chip = document.querySelector(`.wk-chip[data-inp="${sp.inp}"]`);
    if (!chip) {
      chip = document.createElement("span"); chip.className = "wk-chip"; chip.dataset.inp = sp.inp;
      chip.addEventListener("click", (e) => { e.stopPropagation(); e.preventDefault(); });   // 칸을 눌러 파일 고르기 창이 뜨지 않게
      if (sp.zone) anchor.appendChild(chip); else anchor.insertAdjacentElement("afterend", chip);
    }
    const offers = [sp.role, ...(sp.listToo ? ["list"] : [])].map((role) => {
      const mine = rs.filter((r) => r.role === role); return { role, use: sp.multi ? mine : mine.slice(0, 1) };
    }).filter((o) => o.use.length);
    chip.hidden = !offers.length; chip.innerHTML = "";
    for (const o of offers) {
      const names = o.use.map((r) => r.name), b = document.createElement("button");
      b.type = "button"; b.className = "sm"; b.title = names.join("\n");
      b.textContent = `📂 ${wkLabel(wkCur())} ${o.role !== sp.role ? WK_ROLES[o.role].label + " " : ""}파일 넣기 · ${names[0]}${names.length > 1 ? ` 외 ${names.length - 1}개` : ""}`;
      b.onclick = (e) => { e.stopPropagation(); wkInject(sp, o.role, o.use); };
      chip.appendChild(b);
    }
  }
}
function wkBar() {   // 머리 띠 아래 주차 띠 (메일 작성기에는 넣지 않음)
  const h = document.querySelector("body>header"); if (!h || $("wkBar")) return;
  const d = document.createElement("div"); d.id = "wkBar"; d.className = "wk-bar";
  h.insertAdjacentElement("afterend", d); wkBarRender();
  d.addEventListener("click", (e) => {
    const b = e.target.closest("button[data-wk]"); if (!b) return;
    const k = b.dataset.wk; wkSetCur(k === "now" ? wkKey() : wkShift(wkCur(), +k));
  });
}
async function wkBarRender() {
  const d = $("wkBar"); if (!d) return;
  const week = wkCur(); let n = 0; try { n = (await wkList(week)).length; } catch (e) {}
  const q = location.search, hub = (wkPage() === "week.html" ? "" : `<a class="btn sm" href="week.html${q}">🗓 주차 한눈에 →</a>`);
  d.innerHTML = `<b>🗓 ${esc(wkLabel(week))}</b> <span class="wk-mut">${esc(week)} · ${esc(wkRange(week))}</span>`
    + `<button type="button" class="sm" data-wk="-1" title="지난주">◀</button><button type="button" class="sm" data-wk="1" title="다음 주">▶</button>`
    + (week !== wkKey() ? `<button type="button" class="sm" data-wk="now">이번 주로</button>` : "")
    + `<span class="wk-mut">이 주에 모아 둔 파일 <b>${n}</b>개 · 파일을 넣으면 이 주에 저절로 모입니다</span><span style="flex:1"></span>${hub}`;
}
function wkStyle() {
  if ($("wkStyle")) return;
  const s = document.createElement("style"); s.id = "wkStyle";
  s.textContent = `.wk-bar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;padding:8px 24px;background:#EAF1F8;border-bottom:1px solid #c3d0de;font-size:13px}
.wk-bar .wk-mut{color:#2b2f36}.wk-bar button.sm,.wk-bar a.btn{padding:4px 10px;font-size:13px}
.wk-chip{display:flex;gap:6px;flex-wrap:wrap;margin-top:8px}.wk-chip[hidden]{display:none}.wk-chip button{background:#EAF1F8;color:#1F4470;border:1px solid #c3d0de;border-radius:4px;padding:5px 10px;font-size:13px;cursor:pointer;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.wk-chip button:hover{background:#dbe7f3}
html.wk-index:not(.me) .wk-chip{display:none!important}`;
  document.head.appendChild(s);
}
function wkInit() {
  const page = wkPage(), specs = WK_PAGES[page];
  wkStyle();
  if (page === "index.html") document.documentElement.classList.add("wk-index");   // 계장님 화면에서는 단추를 숨긴다
  else if (specs || page === "week.html") wkBar();
  document.addEventListener("wk:cur", () => { wkBarRender(); wkChips(); });
  document.addEventListener("wk:changed", () => wkBarRender());
  if (!specs) return;
  // 파일을 넣으면 저장: 화면의 처리보다 먼저(capture) 파일 목록을 잡는다(처리 뒤 칸을 비우는 화면이 있어서)
  document.addEventListener("change", (e) => {
    const sp = specs.find((s) => s.inp === e.target.id); if (sp) wkSaveFiles(sp, [...(e.target.files || [])]);
  }, true);
  // 칸에 끌어다 놓기: input을 거치지 않는 화면(출고 점검 등)도 있어 drop도 잡는다
  document.addEventListener("drop", (e) => {
    const z = e.target.closest && e.target.closest("[id]"); if (!z || !e.dataTransfer) return;
    const sp = specs.find((s) => s.zone && (z.id === s.zone || z.closest("#" + s.zone))); if (sp) wkSaveFiles(sp, [...e.dataTransfer.files]);
  }, true);
  wkChips();
}
if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", wkInit); else wkInit();
