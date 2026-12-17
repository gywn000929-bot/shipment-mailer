/* 아침 메일 정리(inbox_router.py)가 저장한 첨부를 이 화면 파일 칸에 바로 넣기
   - 이 PC의 메일 작성기 프로그램(web_app.py, 127.0.0.1)이 메일첨부 폴더의 파일을 넘겨준다. 인터넷으로는 나가지 않는다.
   - 주소에 ?inbox=<파일id>&slot=<칸> 이 있으면 열리자마자 그 파일을 넣는다 (today.html 의 "화면에 넣기" 링크)
   - <div id="ibBar" data-types="ket_ship" data-slots='{"ship":"cmpShipFiles"}'></div> 가 있으면
     "📧 메일에서 받은 파일" 버튼을 보여 주고, 누르면 최근 정리한 메일의 해당 종류 첨부를 골라 넣을 수 있다
   - data-ext="xlsx,xls" 이면 그 확장자 파일만 보여 준다. data-wait="config" 이면 설정(CONFIG)을 다 불러온 뒤에 넣는다 */
"use strict";
const IB_LOOPBACK = { targetAddressSpace: "loopback" };
const IB_BASE_KEY = "inbox_bridge_base";
async function ibFindBridge() {
  const local = /^(127\.0\.0\.1|localhost)$/.test(location.hostname) ? [location.origin] : [];
  const saved = sessionStorage.getItem(IB_BASE_KEY);
  const bases = [...new Set([...local, ...(saved ? [saved] : []), ...[8765, 8766, 8767, 8768, 8769].map((p) => "http://127.0.0.1:" + p)])];
  const one = async (base) => {
    const ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 12000);
    try {
      const r = await fetch(base + "/api/ping", { signal: ctl.signal, cache: "no-store", ...IB_LOOPBACK });
      const j = await r.json(); if (j && j.app === "mailmaker") return base;
    } finally { clearTimeout(t); }
    throw new Error("not mailmaker");
  };
  try { const b = await Promise.any(bases.map(one)); sessionStorage.setItem(IB_BASE_KEY, b); return b; } catch { return null; }
}
const IB_NO_BRIDGE = "이 PC의 메일 작성기 프로그램(MailMakerOutlook)에 연결하지 못했습니다. 바탕화면 MailMakerOutlook 아이콘을 더블클릭하고, 브라우저가 '로컬 네트워크 접근'을 물으면 [허용]을 누른 뒤 다시 해 보세요.";
async function ibApi(path, body) {
  const base = await ibFindBridge();
  if (!base) throw new Error(IB_NO_BRIDGE);
  const opt = body === undefined ? { cache: "no-store", ...IB_LOOPBACK }
    : { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body), ...IB_LOOPBACK };
  const r = await fetch(base + path, opt);
  const j = await r.json();
  if (!j.ok) throw new Error(j.error || "알 수 없는 오류");
  return j;
}
/** 저장된 첨부(id = 메일첨부 폴더 안 경로)를 File 로 받는다 */
async function ibFile(id) {
  const base = await ibFindBridge();
  if (!base) throw new Error(IB_NO_BRIDGE);
  const r = await fetch(`${base}/api/inbox/file?id=${encodeURIComponent(id)}`, { cache: "no-store", ...IB_LOOPBACK });
  if (!r.ok) throw new Error("파일을 찾지 못했습니다: " + id.split("/").pop());
  const name = id.split("/").pop().replace(/^\d{4}_[^_]*_/, "");   // 저장 이름 앞의 "MMDD_업체_" 는 떼고 원래 이름으로
  return new File([await r.blob()], name);
}
/** 파일 칸(input type=file)에 파일을 넣고, 손으로 넣은 것처럼 change 를 보낸다 */
async function ibLoadInto(inputId, ids) {
  const inp = document.getElementById(inputId);
  if (!inp) throw new Error("이 화면에 그 칸이 없습니다: " + inputId);
  const files = [];
  for (const id of ids) files.push(await ibFile(id));
  const dt = new DataTransfer();
  files.forEach((f) => dt.items.add(f));
  inp.files = dt.files;
  inp.dispatchEvent(new Event("change"));
  return files;
}
function ibMsg(text, warn) {
  const el = document.getElementById("ibMsg"); if (!el) { if (warn) alert(text); return; }
  el.textContent = text; el.className = warn ? "warn" : "mut";
}
async function ibInitBar() {
  const bar = document.getElementById("ibBar");
  const slots = bar ? JSON.parse(bar.dataset.slots || "{}") : {};
  const q = new URLSearchParams(location.search);
  if (bar) {
    bar.innerHTML = `<button class="sm" id="ibBtn" type="button">📧 메일에서 받은 파일 넣기</button> <span id="ibMsg" class="mut">아침 메일 정리(🌅 오늘 메일 정리 화면)에서 저장한 첨부를 바로 넣습니다</span><div id="ibList"></div>`;
    document.getElementById("ibBtn").addEventListener("click", () => ibShowList(bar, slots));
  }
  const ids = (q.get("inbox") || "").split("|").filter(Boolean);
  if (ids.length && bar && bar.dataset.wait === "config") {   // 화면이 설정 엑셀을 다 읽어야 파일을 받을 수 있는 곳(입고 파일)
    for (let n = 0; n < 80 && !(typeof CONFIG !== "undefined" && CONFIG); n++) await new Promise((r) => setTimeout(r, 250));
  }
  if (ids.length) {
    const slot = slots[q.get("slot") || ""] || Object.values(slots)[0];
    ibMsg("⏳ 메일에서 받은 파일을 가져오는 중...");
    try { const fs = await ibLoadInto(slot, ids); ibMsg(`✅ 메일에서 받은 파일을 넣었습니다: ${fs.map((f) => f.name).join(", ")}`); }
    catch (e) { ibMsg("⚠ " + (e.message || e), true); }
  }
}
async function ibShowList(bar, slots) {
  const box = document.getElementById("ibList");
  const types = (bar.dataset.types || "").split(",").filter(Boolean);
  ibMsg("⏳ 이 PC의 메일 작성기 프로그램에 연결하는 중...");
  try {
    const j = await ibApi("/api/inbox/today");
    const t = j.today;
    if (!t) { ibMsg("아직 메일 정리를 한 번도 하지 않았습니다. 🌅 오늘 메일 정리 화면에서 [지금 메일 정리]를 누르세요.", true); return; }
    const exts = (bar.dataset.ext || "").split(",").map((x) => x.trim().toLowerCase()).filter(Boolean);
    const okFile = (f) => !exts.length || exts.includes(String(f.name).split(".").pop().toLowerCase());
    const mails = t.mails.filter((m) => (!types.length || types.includes(m.type)) && m.files.some(okFile)).map((m) => ({ ...m, files: m.files.filter(okFile) }));
    ibMsg(`${t.generated} 정리 기준 · 해당 메일 ${mails.length}통`);
    const slotKeys = Object.keys(slots);
    box.innerHTML = mails.length ? `<table class="grid" style="margin-top:6px"><tr><th>받은 때</th><th>보낸 곳</th><th>파일</th></tr>` + mails.map((m) => `<tr><td>${esc(m.received.slice(5))}</td><td>${esc(m.vendor)}</td><td>` +
      m.files.map((f) => `${esc(f.name)} ` + slotKeys.map((k) => `<button type="button" class="sm pri" data-ib="${esc(f.id)}" data-slot="${esc(k)}">넣기${slotKeys.length > 1 ? " (" + esc(k) + ")" : ""}</button>`).join(" ")).join("<br>") + `</td></tr>`).join("") + `</table>`
      : `<div class="hint">최근 정리한 메일에 이 화면에 넣을 파일이 없습니다.</div>`;
    box.querySelectorAll("button[data-ib]").forEach((b) => b.addEventListener("click", async () => {
      try { const fs = await ibLoadInto(slots[b.dataset.slot], [b.dataset.ib]); ibMsg(`✅ 넣었습니다: ${fs[0].name}`); b.textContent = "✔ 넣음"; }
      catch (e) { ibMsg("⚠ " + (e.message || e), true); }
    }));
  } catch (e) { ibMsg("⚠ " + (e.message || e), true); }
}
window.addEventListener("DOMContentLoaded", ibInitBar);
