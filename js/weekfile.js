/* 이번 주 리스트 한 번만 넣기 (홈·메일 작성기·발주 점검·연호·업체별 품목·리스트 비교가 같이 씀)
   - 「선박 및 에어리스트」 엑셀을 어느 화면에든 한 번 넣으면 이 PC 브라우저(IndexedDB)에 그 주 동안 보관한다.
   - 다른 화면의 리스트 칸에 「↺ 이번 주 리스트 다시 넣기」 버튼이 생긴다. 누르면 사람이 파일을 넣은 것과 똑같이
     그 칸에 파일을 넣고 change 이벤트를 보낸다 → 원래 화면의 동작·결과는 바뀌지 않는다.
   - 주가 바뀌면 지난 주 파일은 쓰지 않는다.
   - 같이 쓰기(2026-12-18, 사용자 결정): 남효주 PC에서 「계장님 PC에도 올리기」를 누르면 그 리스트를 이 저장소(공개)의
     weeklist/current.xlsx · current.json 에 올린다(GitHub 토큰은 그 PC 브라우저에만 저장). 다른 PC는 화면을 열 때
     같은 사이트의 weeklist/current.json 을 보고, 이번 주 것이고 이 PC 것보다 새 것이면 받아서 보관한다.
     올릴 때 weeklist/history/ 에 주별 기록도 남긴다(ETD 비교용). 이 weeklist/ 파일들 말고는 PC 밖으로 보내지 않는다.
   - 리스트 같지 않은 파일이면 저장하지 않고, 칸 안에 쉬운 말로 알려 준다(원래 화면 동작은 막지 않음).
   저장 이름(바꾸지 않는다): IndexedDB "gj_weekfile" / 저장소 "f" / 키 "list",  localStorage "gj_weekfile_v1"(이름·시각·쓴 곳) */
"use strict";
(function () {
  const DB = "gj_weekfile", ST = "f", KEY = "list", META = "gj_weekfile_v1";
  const p2 = (n) => String(n).padStart(2, "0");
  const ymd = (d) => `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`;
  const monday = (d = new Date()) => { const x = new Date(d); x.setHours(0, 0, 0, 0); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return x; };
  const thisWk = () => ymd(monday());
  const stamp = (iso) => { const d = new Date(iso); return `${d.getMonth() + 1}/${d.getDate()}(${"일월화수목금토"[d.getDay()]}) ${p2(d.getHours())}:${p2(d.getMinutes())}`; };
  const metaGet = () => { try { return JSON.parse(localStorage.getItem(META) || "null"); } catch (e) { return null; } };
  const metaSet = (m) => { try { localStorage.setItem(META, JSON.stringify(m)); } catch (e) {} };

  function idb() {
    return new Promise((ok, no) => {
      if (!window.indexedDB) return no(new Error("이 브라우저는 파일 보관을 지원하지 않습니다"));
      const r = indexedDB.open(DB, 1);
      r.onupgradeneeded = () => { if (!r.result.objectStoreNames.contains(ST)) r.result.createObjectStore(ST); };
      r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error);
    });
  }
  async function idbDo(mode, fn) {
    const db = await idb();
    return new Promise((ok, no) => { const tx = db.transaction(ST, mode), req = fn(tx.objectStore(ST)); tx.oncomplete = () => { db.close(); ok(req && req.result); }; tx.onerror = () => { db.close(); no(tx.error); }; });
  }

  /* 리스트인지 보기: 맨 위 15줄 안에 [ITEM CD·MAKER·ETD…] 또는 [ITEM CD·MAKER·Purchase request(또는 Remain)] 머리글이 있는 시트 */
  const hk = (v) => String(v ?? "").replace(/\s+/g, "").toUpperCase();
  async function check(file) {
    if (!/\.xlsx?$/i.test(file.name)) return { ok: false, why: "엑셀 파일(.xlsx·.xls)이 아닙니다." };
    if (typeof XLSX === "undefined") return { ok: false, why: "" };
    let wb; try { wb = XLSX.read(await file.arrayBuffer(), { type: "array", sheetRows: 20 }); } catch (e) { return { ok: false, why: "엑셀을 열지 못했습니다. 파일이 깨졌거나 암호가 걸려 있을 수 있어요." }; }
    let ship = false, air = false;
    for (const sn of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: null }).slice(0, 15).map((r) => (r || []).map(hk));
      if (rows.some((h) => h.includes("ITEMCD") && h.includes("MAKER") && h.some((c) => c.startsWith("ETD")))) ship = true;
      if (rows.some((h) => h.includes("ITEMCD") && h.includes("MAKER") && (h.includes("PURCHASEREQUEST") || h.includes("REMAIN")))) air = true;
    }
    return ship || air ? { ok: true, ship, air } : { ok: false, why: "선박 표(ITEM CD·MAKER·ETD 칸)도 에어 표(Purchase request·Remain 칸)도 없습니다." };
  }

  async function save(file, from, when) {
    const buf = await file.arrayBuffer(), at = when || new Date().toISOString(), wk = thisWk();
    await idbDo("readwrite", (s) => s.put({ name: file.name, type: file.type, wk, at, buf }, KEY));
    const old = metaGet(), used = old && old.wk === wk ? old.used || {} : {};
    used[from] = at; metaSet({ wk, name: file.name, at, used });
  }
  function markUsed(from) { const m = metaGet(); if (m && m.wk === thisWk()) { m.used = m.used || {}; m.used[from] = new Date().toISOString(); metaSet(m); } }
  /* 이번 주에 넣어 둔 리스트 정보 (없거나 지난 주 것이면 null) */
  function info() { const m = metaGet(); return m && m.wk === thisWk() && m.name ? m : null; }
  async function load() {
    const r = await idbDo("readonly", (s) => s.get(KEY));
    if (!r || r.wk !== thisWk()) return null;
    return new File([r.buf], r.name, { type: r.type || "" });
  }
  async function clear() { try { await idbDo("readwrite", (s) => s.delete(KEY)); } catch (e) {} try { localStorage.removeItem(META); } catch (e) {} }

  /* 화면마다 리스트 칸: zone(끌어다 놓는 곳) · input(파일 칸) · keep(여기에 넣은 파일을 이번 주 리스트로 보관할지) · warn(아니면 알려 줄지) */
  const path = location.pathname;
  const IN_GJ = /\/gj\//.test(path), PAGE = (path.split("/").pop() || "index.html");
  const SPOTS = IN_GJ ? ({
    "look.html": [{ zone: "#drop", input: "#file", from: "look", keep: true, warn: true }],
    "diff.html": [{ zone: "#dA", input: "#fA", from: "diffA", keep: false, warn: false, auto: true, label: "↺ 이번 주 리스트를 「전」에 넣기" }, { zone: "#dB", input: "#fB", from: "diff", keep: true, warn: true }],
  }[PAGE] || []) : ({
    "index.html": [{ zone: "#dropShip", input: "#ship", from: "mon", keep: true, warn: true }, { zone: "#dropOrdList", input: "#ordList", from: "ord", keep: true, warn: true }],
    "yeonho.html": [{ zone: '.drop[data-k="list"]', input: '.drop[data-k="list"] input', from: "yh", keep: true, warn: false }],
    // 입고 파일: 업체 회신 엑셀도 같은 머리줄이라 여기 넣은 파일은 보관하지 않는다(keep:false). 리스트를 넣으면 업체별로 나뉘어 요청 수량이 채워진다
    "inbound.html": [{ zone: "#dropIn", input: "#inFiles", from: "inb", keep: false, warn: false, label: "↺ 이번 주 리스트 넣기 (업체별로 나눠 줌)" },
      { zone: "#jstWeeklyRow", input: "#jstWeekly", from: "jst", keep: false, warn: false, label: "↺ 이번 주 리스트 넣기" }],
  }[PAGE] || []);

  function bar(spot) {
    const z = document.querySelector(spot.zone); if (!z) return null;
    let b = z.querySelector(".wfBar");
    if (!b) {
      b = document.createElement("div"); b.className = "wfBar";
      b.style.cssText = "margin-top:8px;font-size:13px;line-height:1.5;text-align:left;flex-basis:100%";   // 줄(.row) 안에 있어도 한 줄을 다 쓰게
      // 칸을 누르면 파일 고르는 창이 열리므로, 이 안의 클릭은 칸까지 올라가지 않게 막는다
      b.addEventListener("click", (e) => { if (e.target.closest("button")) { e.preventDefault(); e.stopPropagation(); } });
      z.appendChild(b);
    }
    return b;
  }
  function showReuse(spot) {
    const b = bar(spot); if (!b) return; const m = info();
    const btn = b.querySelector("button.wfUse"), warn = b.querySelector(".wfWarn");
    if (!m) { if (btn) btn.remove(); return; }
    const txt = `${spot.label || "↺ 이번 주 리스트 다시 넣기"} · ${m.name} (${stamp(m.at)} 넣음)`;
    if (btn) { btn.textContent = txt; return; }
    const nb = document.createElement("button"); nb.type = "button"; nb.className = "wfUse";
    nb.style.cssText = "display:block;width:100%;padding:7px 10px;border:1px solid #2c5282;border-radius:8px;background:#e8f0fb;color:#1e3a5f;font:inherit;font-weight:700;cursor:pointer;white-space:normal;text-align:left";
    nb.textContent = txt; nb.title = "이 PC에 보관해 둔 이번 주 「선박 및 에어리스트」를 이 칸에 넣습니다";
    nb.addEventListener("click", () => use(spot));
    b.insertBefore(nb, warn || null);
  }
  function showWarn(spot, text) {
    const b = bar(spot); if (!b) return; let w = b.querySelector(".wfWarn");
    if (!text) { if (w) w.remove(); return; }
    if (!w) { w = document.createElement("div"); w.className = "wfWarn"; w.style.cssText = "margin-top:6px;padding:7px 10px;border-radius:8px;background:#fff4e0;color:#8a4b00;font-weight:600"; b.appendChild(w); }
    w.textContent = text;
  }
  async function use(spot, quiet) {
    let f = null; try { f = await load(); } catch (e) {}
    if (!f) { showWarn(spot, "보관해 둔 이번 주 리스트가 없습니다. 리스트 엑셀을 직접 넣어 주세요."); showReuse(spot); return false; }
    const inp = document.querySelector(spot.input); if (!inp) return false;
    const dt = new DataTransfer(); dt.items.add(f);
    USING = true;
    try { inp.files = dt.files; inp.dispatchEvent(new Event("change", { bubbles: true })); } finally { USING = false; }
    markUsed(spot.from); showWarn(spot, "");
    if (!quiet && typeof toast === "function") toast(`이번 주 리스트(${f.name})를 넣었습니다.`);
    else if (!quiet && typeof gjToast === "function") gjToast(`이번 주 리스트(${f.name})를 넣었습니다.`);
    return true;
  }
  let USING = false;
  /* 사람이 파일을 넣을 때(고르기·끌어다 놓기): 원래 화면보다 먼저(capture) 파일을 받아 두고, 리스트면 보관 */
  async function took(spot, file) {
    if (!file || USING) return;
    const r = await check(file);
    if (r.ok) {
      showWarn(spot, "");
      if (spot.keep) { try { await save(file, spot.from); } catch (e) { /* 보관 못 해도 원래 화면은 그대로 동작 */ } SPOTS.forEach(showReuse); }
    } else if (spot.warn && r.why) {
      showWarn(spot, `⚠ 이 파일은 「선박 및 에어리스트」가 아닌 것 같아요 (${file.name}). ${r.why} 남효주의 「선박 및 에어리스트의 건」 메일에 붙은 엑셀을 넣어 주세요.`);
    }
  }
  function spotOf(el, key) { return SPOTS.find((s) => { const t = document.querySelector(s[key]); return t && (t === el || (key === "zone" && t.contains(el))); }); }
  /* ---- 같이 쓰기: 올린 리스트 받기(누구나) · 올리기(토큰 있는 PC) ---- */
  const SITE = (() => { try { return new URL("../", document.currentScript.src).href; } catch (e) { return new URL("./", location.href).href; } })();
  const REPO = "gywn000929-bot/shipment_mailer-", DIR = "weeklist", TOK = "gj_gh_token", SH = "gj_weekfile_shared";
  async function sharedInfo() {   // 올라가 있는 리스트 정보 (없으면 null)
    try { const r = await fetch(`${SITE}${DIR}/current.json?t=${Date.now()}`, { cache: "no-store" }); return r.ok ? await r.json() : null; } catch (e) { return null; }
  }
  async function pull() {   // 이번 주에 올린 리스트가 이 PC 것보다 새 것이면 받아서 보관
    const m = await sharedInfo(); if (!m || m.wk !== thisWk() || !m.at) return false;
    const mine = info(); if (mine && mine.at >= m.at) return false;
    try {
      const r = await fetch(`${SITE}${DIR}/current.xlsx?t=${encodeURIComponent(m.at)}`, { cache: "no-store" }); if (!r.ok) return false;
      const blob = await r.blob(), now = info(); if (now && now.at >= m.at) return false;   // 받는 사이에 이 PC에서 새 리스트를 넣었으면 그대로 둔다
      await save(new File([blob], m.name, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), "shared", m.at);
      try { localStorage.setItem(SH, m.at); } catch (e) {}
      SPOTS.forEach(showReuse); window.dispatchEvent(new CustomEvent("weekfile", { detail: m })); return true;
    } catch (e) { return false; }
  }
  const token = (v) => { try { if (v === undefined) return localStorage.getItem(TOK) || ""; if (v) localStorage.setItem(TOK, v); else localStorage.removeItem(TOK); } catch (e) {} return v || ""; };
  async function gh(path, opt = {}) {
    const r = await fetch(`https://api.github.com/repos/${REPO}/contents/${path}`, { ...opt, headers: { Authorization: `Bearer ${token()}`, Accept: "application/vnd.github+json", ...(opt.headers || {}) } });
    if (r.status === 401 || r.status === 403) throw new Error("GitHub 열쇠(토큰)가 맞지 않거나 권한이 없습니다. 열쇠를 다시 넣어 주세요.");
    return r;
  }
  async function putFile(path, b64, msg) {
    const g = await gh(`${path}?ref=main`), sha = g.ok ? (await g.json()).sha : undefined;
    const r = await gh(path, { method: "PUT", body: JSON.stringify({ message: msg, content: b64, branch: "main", ...(sha ? { sha } : {}) }) });
    if (!r.ok) throw new Error(`올리지 못했습니다 (${r.status}).`);
  }
  const b64 = (bytes) => { let bin = ""; for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000)); return btoa(bin); };
  const b64json = (o) => btoa(unescape(encodeURIComponent(JSON.stringify(o, null, 1))));
  async function push() {   // 이 PC에 보관한 이번 주 리스트를 올린다 (주별 기록에도 같이 남김)
    if (!token()) throw new Error("GitHub 열쇠(토큰)가 없습니다.");
    const f = await load(), m = info(); if (!f || !m) throw new Error("이 PC에 보관한 이번 주 리스트가 없습니다. 먼저 리스트를 만들거나 넣어 주세요.");
    const bytes = new Uint8Array(await f.arrayBuffer());
    const meta = { wk: m.wk, name: f.name, at: m.at };
    await putFile(`${DIR}/current.xlsx`, b64(bytes), `이번 주 리스트 올림: ${f.name}`);
    await putFile(`${DIR}/current.json`, b64json(meta), `이번 주 리스트 정보: ${f.name}`);
    try { localStorage.setItem(SH, m.at); } catch (e) {}
    try { await record(f); } catch (e) { console.error(e); }   // 기록은 못 남겨도 이번 주 리스트 올리기는 된 것
    return meta;
  }

  /* ---- 주별 기록 (2026-12-19): weeklist/history/<주 월요일>.xlsx + index.json [{wk,name,at,file}] ----
     주는 선박 시트의 첫 ETD(금요일)가 든 주의 월요일. 읽지 못하면 이번 주. ETD 비교 화면(etd.html)이 씀 */
  const MON = { JAN: 0, FEB: 1, MAR: 2, APR: 3, MAY: 4, JUN: 5, JUL: 6, AUG: 7, SEP: 8, OCT: 9, NOV: 10, DEC: 11 };
  function etdDate(v) {   // "ETD 25-DEC-26" → Date
    const m = String(v || "").toUpperCase().match(/(\d{1,2})[-\s]*([A-Z]{3})[A-Z]*[-\s]*(\d{2,4})/); if (!m || !(m[2] in MON)) return null;
    const y = +m[3] < 100 ? 2000 + +m[3] : +m[3]; return new Date(y, MON[m[2]], +m[1]);
  }
  async function listWk(file) {
    if (typeof XLSX === "undefined") return thisWk();
    try {
      const wb = XLSX.read(await file.arrayBuffer(), { type: "array", sheetRows: 20 });
      const names = [...wb.SheetNames].sort((a, b) => (/선박/.test(b) ? 1 : 0) - (/선박/.test(a) ? 1 : 0));
      for (const sn of names) for (const r of XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: null })) {
        const h = (r || []).map(hk); if (!(h.includes("ITEMCD") && h.includes("MAKER"))) continue;
        const d = h.filter((c) => c.startsWith("ETD")).map(etdDate).filter(Boolean).sort((a, b) => a - b)[0];
        if (d) return ymd(monday(d));
      }
    } catch (e) {}
    return thisWk();
  }
  async function records() {   // 올라가 있는 기록 (새 주가 앞)
    try { const r = await fetch(`${SITE}${DIR}/history/index.json?t=${Date.now()}`, { cache: "no-store" }); return r.ok ? (await r.json()).sort((a, b) => (a.wk < b.wk ? 1 : -1)) : []; } catch (e) { return []; }
  }
  async function record(file, wk) {   // 리스트 파일 하나를 그 주 기록으로 올린다 (같은 주가 있으면 바꿈)
    if (!token()) throw new Error("GitHub 열쇠(토큰)가 없습니다.");
    wk = wk || await listWk(file);
    const at = new Date().toISOString(), path = `history/${wk}.xlsx`;
    await putFile(`${DIR}/${path}`, b64(new Uint8Array(await file.arrayBuffer())), `주간 리스트 기록: ${file.name}`);
    const g = await gh(`${DIR}/history/index.json?ref=main`);
    let list = []; if (g.ok) { try { list = JSON.parse(decodeURIComponent(escape(atob((await g.json()).content.replace(/\s/g, ""))))); } catch (e) { list = []; } }
    list = list.filter((x) => x.wk !== wk); list.push({ wk, name: file.name, at, file: path }); list.sort((a, b) => (a.wk < b.wk ? 1 : -1));
    await putFile(`${DIR}/history/index.json`, b64json(list), `주간 리스트 기록 목록: ${file.name}`);
    return { wk, name: file.name, at, file: path };
  }
  async function recordFile(x) {   // 기록 하나를 File 로
    const r = await fetch(`${SITE}${DIR}/${x.file}?t=${encodeURIComponent(x.at)}`, { cache: "no-store" }); if (!r.ok) throw new Error(`기록을 받지 못했습니다 (${r.status}). 올린 지 1~2분 안이면 잠시 뒤 다시 열어 주세요.`);
    return new File([await r.blob()], x.name);
  }
  function wire() {
    pull();
    if (!SPOTS.length) return;
    document.addEventListener("change", (e) => { const s = spotOf(e.target, "input"); if (s && e.target.files && e.target.files[0]) took(s, e.target.files[0]); }, true);
    document.addEventListener("drop", (e) => { const s = e.target && e.target.closest ? spotOf(e.target, "zone") : null; if (s && e.dataTransfer && e.dataTransfer.files[0]) took(s, e.dataTransfer.files[0]); }, true);
    SPOTS.forEach(showReuse);
    // 홈에서 「이번 주 리스트로 열기」로 왔으면(?wf=1) 첫 번째 칸에 바로 넣는다. 메일 작성기는 설정을 다 불러온 뒤에 넣는다
    if (new URLSearchParams(location.search).get("wf") === "1" && info()) {
      const seen = (s) => document.querySelector(s.input) && document.querySelector(s.zone) && document.querySelector(s.zone).offsetParent !== null;
      const spot = SPOTS.find((s) => s.auto && seen(s)) || SPOTS.find((s) => s.keep && seen(s)) || SPOTS.find((s) => s.keep);
      if (!spot) return;
      let n = 0; const go = () => { const ready = typeof CONFIG === "undefined" || !!CONFIG; if (ready || ++n > 60) use(spot); else setTimeout(go, 250); };
      setTimeout(go, 300);
    }
  }
  if (document.readyState === "loading") window.addEventListener("DOMContentLoaded", () => setTimeout(wire, 0)); else setTimeout(wire, 0);

  window.WeekFile = { info, load, save, check, clear, markUsed, thisWk, stamp, pull, push, sharedInfo, token, records, record, recordFile, listWk, etdDate, sharedAt: () => { try { return localStorage.getItem(SH) || ""; } catch (e) { return ""; } } };
})();
