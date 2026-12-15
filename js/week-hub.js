/* 주차 출하 사이클 (week.html): 고른 주에 모인 파일을 단계별로 보여 주고, 인보이스 ↔ 수출필증을 맞춘다.
   파일은 week.js 저장소(이 PC 브라우저)에서만 읽는다. */
"use strict";
const WH_PHASES = [
  { t: "1. 주간 리스트", d: "태국 요청 파일로 선박 및 에어리스트를 만듭니다", roles: ["request", "list"],
    go: { request: [["list.html", "📋 리스트 만들기"]], list: [["index.html", "📮 출하 요청 메일"], ["inbound.html", "📥 입고 파일"], ["chulgo.html", "🚢 출고 점검"]] } },
  { t: "2. 출하 요청", d: "리스트로 업체별 출하 요청 · REMAIN · 주문서 메일을 만듭니다", roles: ["remain", "order"],
    go: { remain: [["index.html", "📮 메일 작성기 (수요일)"]], order: [["index.html", "📮 주문서 메일"]] } },
  { t: "3. 입고", d: "업체 회신 · KET 출하내역 · 전산 입고를 맞춰 봅니다", roles: ["reply", "ketShip", "inbound"],
    go: { reply: [["inbound.html", "📥 입고 파일 만들기"]], ketShip: [["ket.html", "📦 KET 대기건"], ["ket-check.html", "🔍 출하 ↔ 입고"]], inbound: [["ket-check.html", "🔍 출하 ↔ 입고"], ["invoice.html", "🧾 인보이스 대조"]] } },
  { t: "4. 출고 · 인보이스 · 필증", d: "출고 점검, 인보이스 수량 대조, 수출필증 확인", roles: ["outbound", "invoice", "permit"],
    go: { outbound: [["chulgo.html", "🚢 출고 점검"]], invoice: [["invoice.html", "🧾 인보이스 대조"]], permit: [] } },
];
let WH_RECS = [];
const whQ = (h) => h + location.search;

async function whRender() {
  const week = wkCur();
  try { WH_RECS = await wkList(week); } catch (e) { WH_RECS = []; toast(String(e.message || e)); }
  const by = (role) => WH_RECS.filter((r) => r.role === role);
  // 흐름 띠
  let nextSet = false;
  $("whFlow").innerHTML = WH_PHASES.map((p) => {
    const n = p.roles.reduce((s, r) => s + by(r).length, 0), done = n > 0;
    const cls = done ? "done" : !nextSet ? ((nextSet = true), "next") : "";
    return `<div class="${cls}"><b>${esc(p.t)}</b>${done ? `파일 ${n}개` : cls === "next" ? "다음에 할 단계" : "아직 없음"}</div>`;
  }).join("");
  // 단계별 칸
  $("whPhases").innerHTML = WH_PHASES.map((p, pi) => `<section class="card ph"><h2>${esc(p.t)} <small>${esc(p.d)}</small></h2><div class="roles">${p.roles.map((role) => {
    const R = WK_ROLES[role], fs = by(role);
    return `<div class="role ${fs.length ? "has" : ""}" data-role="${role}"><h3>${R.icon} ${esc(R.label)}<span class="n">${fs.length ? fs.length + "개" : "없음"}</span></h3><div class="d">${esc(R.desc)}</div>`
      + (fs.length ? `<ul>${fs.map((r) => `<li><span class="nm" title="${esc(r.name)}">${esc(r.name)}</span><small>${esc(koStamp(r.at))} · ${wkSize(r.size)}</small><button data-dl="${esc(r.id)}" title="받기">받기</button><button data-del="${esc(r.id)}" title="이 주에서 빼기">✕</button></li>`).join("")}</ul>` : "")
      + `<div class="add" data-add="${role}">＋ 여기에 끌어다 놓거나 눌러서 넣기</div>`
      + `<div class="go">${(p.go[role] || []).map(([h, t]) => `<a class="btn" href="${esc(whQ(h))}">${esc(t)} →</a>`).join("")}</div></div>`;
  }).join("")}</div></section>`).join("");
  whWeeks(); whPermit();
}

async function whWeeks() {
  let ws = []; try { ws = await wkWeeks(); } catch (e) {}
  const cur = wkCur();
  $("whWeeks").innerHTML = ws.length ? "모아 둔 주: " + ws.map((w) => `<button data-week="${esc(w.week)}" class="${w.week === cur ? "on" : ""}">${esc(wkLabel(w.week))} · ${esc(wkRange(w.week))} · ${w.n}개</button>`).join("") : "아직 모아 둔 주가 없습니다.";
}

// ---------------------------------------------------------------- 인보이스 ↔ 필증
const WH_INV_RE = /F\d\s*[A-Z]{2,4}\s*\d{6}\s*-\s*[A-Z0-9]{1,6}(?:\s*\(\s*[A-Z0-9]{1,3}\s*\))?/gi;
const whNo = (s) => String(s).toUpperCase().replace(/\s+/g, "");
const whNos = (text) => uniq((String(text || "").match(WH_INV_RE) || []).map(whNo));
const whBase = (no) => no.replace(/\([^)]*\)$/, "");   // F1DAE261212-ADT(D) ↔ F1DAE261212-ADT 도 같은 건으로
const WH_TXT = {};   // id → 읽은 글자(한 번만 읽기)
async function whInvText(r) {
  if (WH_TXT[r.id] != null) return WH_TXT[r.id];
  let t = r.name;
  try {
    const wb = XLSX.read(r.data, { type: "array" });
    for (const n of wb.SheetNames.slice(0, 3)) t += "\n" + sheetRows(wb, n).slice(0, 40).map((row) => (row || []).map((c) => (c == null ? "" : String(c))).join(" ")).join("\n");
  } catch (e) {}
  return (WH_TXT[r.id] = t);
}
let whPdfP = null;
function whPdfLib() {
  if (window.pdfjsLib) return Promise.resolve(window.pdfjsLib);
  if (!whPdfP) whPdfP = new Promise((ok, no) => {
    const s = document.createElement("script"); s.src = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js";
    s.onload = () => { window.pdfjsLib.GlobalWorkerOptions.workerSrc = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js"; ok(window.pdfjsLib); };
    s.onerror = () => no(new Error("PDF 읽기 도구를 불러오지 못했습니다")); document.head.appendChild(s);
  });
  return whPdfP;
}
async function whPermitText(r) {
  if (WH_TXT[r.id] != null) return WH_TXT[r.id];
  let t = r.name;
  if (/\.pdf$/i.test(r.name) && !whNos(r.name).length) {   // 파일 이름에 번호가 없을 때만 PDF 글자를 읽는다(앞 2쪽)
    try {
      const lib = await whPdfLib(), doc = await lib.getDocument({ data: new Uint8Array(r.data.slice(0)) }).promise;
      for (let p = 1; p <= Math.min(2, doc.numPages); p++) t += "\n" + (await (await doc.getPage(p)).getTextContent()).items.map((i) => i.str).join(" ");
    } catch (e) { console.error(e); }
  }
  return (WH_TXT[r.id] = t);
}
async function whPermit() {
  const invs = WH_RECS.filter((r) => r.role === "invoice"), pms = WH_RECS.filter((r) => r.role === "permit");
  const extra = whNos($("whInvExtra").value);
  if (!invs.length && !pms.length && !extra.length) { $("whPermit").textContent = "인보이스와 필증을 넣으면 여기에 나옵니다."; return; }
  $("whPermit").textContent = "읽는 중…";
  const inv = {}, pm = {};   // 번호(기본형) → [파일 이름]
  const add = (m, no, name) => { const k = whBase(no); (m[k] = m[k] || { no, files: [] }).files.push(name); };
  for (const r of invs) for (const no of whNos(await whInvText(r))) add(inv, no, r.name);
  for (const no of extra) add(inv, no, "직접 적음");
  const pmNoNum = [];
  for (const r of pms) { const ns = whNos(await whPermitText(r)); if (!ns.length) pmNoNum.push(r.name); ns.forEach((no) => add(pm, no, r.name)); }
  const keys = uniq([...Object.keys(inv), ...Object.keys(pm)]).sort();
  const rows = keys.map((k) => {
    const a = inv[k], b = pm[k];
    const st = a && b ? ["", "✓ 필증 있음"] : a ? ["bad", "⚠ 필증 아직 없음"] : ["warn", "인보이스 없음 (필증만)"];
    return `<tr class="${st[0]}"><td>${esc((a || b).no)}</td><td>${esc(a ? uniq(a.files).join(", ") : "-")}</td><td>${esc(b ? uniq(b.files).join(", ") : "-")}</td><td>${st[1]}</td></tr>`;
  });
  const miss = keys.filter((k) => inv[k] && !pm[k]).length;
  const noInvFound = invs.filter((r) => !whNos(WH_TXT[r.id] || "").length).map((r) => r.name);
  $("whPermit").innerHTML = (keys.length ? `<p><b>${miss ? `필증이 아직 없는 인보이스 ${miss}건` : "모든 인보이스에 필증이 있습니다"}</b> · 인보이스 ${Object.keys(inv).length}건 · 필증 ${Object.keys(pm).length}건</p>`
    + `<table class="grid"><thead><tr><th>인보이스 번호</th><th>인보이스 파일</th><th>필증 파일</th><th>상태</th></tr></thead><tbody>${rows.join("")}</tbody></table>` : "")
    + (noInvFound.length ? `<p class="hint">번호를 못 찾은 인보이스: ${esc(noInvFound.join(", "))} — 아래 칸에 번호를 직접 적어 주세요.</p>` : "")
    + (pmNoNum.length ? `<p class="hint">번호를 못 찾은 필증: ${esc(pmNoNum.join(", "))} — 파일 이름에 인보이스 번호를 넣어 저장하면 맞춰집니다.</p>` : "");
}

// ---------------------------------------------------------------- 버튼
function whPick(role) {
  const i = document.createElement("input"); i.type = "file"; i.multiple = true;
  i.onchange = () => whAdd(role, [...i.files]); i.click();
}
async function whAdd(role, files) {
  if (!files.length) return;
  try { for (const f of files) await wkPut(wkCur(), role, f, "week.html"); toast(`${WK_ROLES[role].label}에 ${files.length}개를 넣었습니다`); } catch (e) { toast(String(e.message || e)); }
  whRender();
}
function initWeekHub() {
  const ph = $("whPhases");
  ph.addEventListener("click", async (e) => {
    const t = e.target, rec = (id) => WH_RECS.find((r) => r.id === id);
    if (t.dataset.dl) { const r = rec(t.dataset.dl); if (r) download(new Blob([r.data], { type: r.type || "" }), r.name); return; }
    if (t.dataset.del) { const r = rec(t.dataset.del); if (r && confirm(`${r.name}\n이 주에서 뺄까요?`)) { await wkDel(r.id); delete WH_TXT[r.id]; whRender(); } return; }
    const a = t.closest("[data-add]"); if (a) whPick(a.dataset.add);
  });
  ph.addEventListener("dragover", (e) => { const a = e.target.closest("[data-add]"); if (a) { e.preventDefault(); a.classList.add("over"); } });
  ph.addEventListener("dragleave", (e) => { const a = e.target.closest("[data-add]"); if (a) a.classList.remove("over"); });
  ph.addEventListener("drop", (e) => { const a = e.target.closest("[data-add]"); if (!a) return; e.preventDefault(); a.classList.remove("over"); whAdd(a.dataset.add, [...e.dataTransfer.files]); });
  $("whWeeks").addEventListener("click", (e) => { const b = e.target.closest("[data-week]"); if (b) wkSetCur(b.dataset.week); });
  $("whInvExtra").addEventListener("change", whPermit);
  $("btnWhExport").onclick = async () => {
    const w = wkCur(); if (!WH_RECS.length) return toast("이 주에 모아 둔 파일이 없습니다");
    download(await wkExport(w), `${w} 출하 데이터.json`);
  };
  $("btnWhImport").onclick = () => $("whImp").click();
  $("whImp").onchange = async () => {
    const f = $("whImp").files[0]; $("whImp").value = ""; if (!f) return;
    try { const r = await wkImport(f); wkSetCur(r.week); toast(`${wkLabel(r.week)} 파일 ${r.n}개를 불러왔습니다`); } catch (e) { toast(String(e.message || e)); }
  };
  $("btnWhClear").onclick = async () => {
    if (!WH_RECS.length || !confirm(`${wkLabel(wkCur())}에 모아 둔 파일 ${WH_RECS.length}개를 모두 지울까요? (원래 파일은 PC에 그대로 있습니다)`)) return;
    for (const r of WH_RECS) await wkDel(r.id); whRender();
  };
  document.addEventListener("wk:cur", whRender);
  whRender();
}
window.addEventListener("DOMContentLoaded", initWeekHub);
