/* 🌅 오늘 메일 정리 (today.html)
   이 PC의 메일 작성기 프로그램(web_app.py)이 클래식 Outlook을 읽어 정리한 결과(today.json)를 보여 준다.
   - 메일은 보내지 않는다. 정형 회신·재요청은 Outlook 임시 보관함 "초안"까지만.
   - 저장한 첨부는 ket-check / 인보이스 대조 화면에 바로 넣을 수 있다(js/inbox-pick.js). */
"use strict";
const TD = { data: null, filter: "", busy: false };
const TD_DRAFT_KEY = "today_make_drafts";
const TD_PAGE_LABEL = { "ket-check.html": "🔍 KET 출하↔입고 대조", "invoice.html": "🧾 인보이스 대조", "check.html": "📝 수주 등록 확인" };

function tdStatus(msg, warn) { const s = $("tdStatus"); s.textContent = msg; s.className = warn ? "warn" : "mut"; }
async function tdLoad() {
  tdStatus("⏳ 이 PC의 메일 작성기 프로그램에 연결하는 중...");
  try {
    const j = await ibApi("/api/inbox/today");
    TD.data = j.today; $("tdRoot").textContent = j.root || "";
    if (!j.today) tdStatus("아직 정리한 적이 없습니다. [▶ 지금 메일 정리]를 누르세요.");
    else tdStatus(`${j.today.generated} 정리 · ${j.today.since} 이후 받은 메일`);
  } catch (e) { tdStatus("⚠ " + (e.message || e), true); }
  tdRender();
}
async function tdRun(days) {
  if (TD.busy) return;
  TD.busy = true; document.querySelectorAll(".tdRunBtn").forEach((b) => (b.disabled = true));
  tdStatus("⏳ Outlook 받은 편지함·보낸 편지함을 읽는 중... (메일이 많으면 1~2분 걸립니다)");
  try {
    const j = await ibApi("/api/inbox/run", { days: days || 0, drafts: $("tdDrafts").checked });
    TD.data = j.today;
    const d = j.today.drafts.length;
    tdStatus(`✅ ${j.today.generated} 정리 끝 · 받은 메일 ${j.today.mails.length}통 · 첨부 저장 ${j.today.saved}개` + (d ? ` · 초안 ${d}통 (Outlook 임시 보관함 확인)` : ""));
  } catch (e) { tdStatus("⚠ 메일 정리 실패: " + (e.message || e) + " (클래식 Outlook이 켜져 있는지 확인하세요)", true); }
  finally { TD.busy = false; document.querySelectorAll(".tdRunBtn").forEach((b) => (b.disabled = false)); }
  tdRender();
}
const tdLabel = (k) => ((TD.data && TD.data.types.find((t) => t.key === k)) || { label: k }).label;
const tdType = (k) => (TD.data && TD.data.types.find((t) => t.key === k)) || {};
function tdGoLink(m, f) {
  const t = tdType(m.type);
  if (!t.page) return "";
  const lab = TD_PAGE_LABEL[t.page] || t.page;
  if (!t.slot) return `<a class="btn sm" href="${esc(t.page)}" target="_blank" rel="noopener">${esc(lab)} ↗</a>`;
  return `<a class="btn sm pri" href="${esc(t.page)}?inbox=${encodeURIComponent(f.id)}&slot=${encodeURIComponent(t.slot)}" target="_blank" rel="noopener">${esc(lab)}에 넣기 ↗</a>`;
}
function tdRender() {
  const d = TD.data;
  ["tdTodo", "tdFu", "tdMails", "tdChips"].forEach((id) => ($(id).innerHTML = ""));
  $("tdFuCard").style.display = $("tdMailCard").style.display = $("tdTodoCard").style.display = d ? "" : "none";
  if (!d) return;
  // 종류별 건수
  $("tdChips").innerHTML = `<span class="chip ${TD.filter ? "" : "on"}" data-f="">전체 ${d.mails.length}</span> ` +
    d.types.filter((t) => t.count).map((t) => `<span class="chip ${TD.filter === t.key ? "on" : ""}" data-f="${esc(t.key)}">${esc(t.label)} ${t.count}</span>`).join(" ");
  $("tdChips").querySelectorAll("[data-f]").forEach((c) => c.addEventListener("click", () => { TD.filter = c.dataset.f; tdRender(); }));

  // 오늘 할 일
  const todo = [];
  for (const k of ["ket_ship", "invoice", "new_po"]) {
    const ms = d.mails.filter((m) => m.type === k);
    if (!ms.length) continue;
    const items = ms.map((m) => (m.files.length ? m.files.map((f) => `${esc(f.name)} ${tdGoLink(m, f)}`).join("<br>") : `${esc(m.subject)} ${tdGoLink(m, { id: "" })}`)).join("<br>");
    todo.push(`<li><b>${esc(tdLabel(k))} ${ms.length}건</b><div style="margin:4px 0 8px">${items}</div></li>`);
  }
  const th = d.mails.filter((m) => m.type === "new_po" || m.type === "th_request");   // 선적 가능일 회신 (ship-reply.html)
  if (th.length) todo.push(`<li><b>✈ 태국 PO·REQUEST 선적 가능일 회신 ${th.length}건</b><div style="margin:4px 0 8px">` +
    th.map((m) => `${esc(m.subject)} <a class="btn sm" href="ship-reply.html?mail=${encodeURIComponent(m.id)}" target="_blank" rel="noopener">✈ 선적 가능일 회신 ↗</a>`).join("<br>") + `</div></li>`);
  const miss = d.statements.missing, sw = d.statements.word || "금일";
  if (miss.length) todo.push(`<li><b>📄 ${sw} 거래명세서 아직 안 온 업체</b>: ${miss.map((v) => esc(v.name) + (v.last ? ` <span class="mut">(마지막 ${esc(v.last)})</span>` : "")).join(", ")}` +
    (d.drafts.some((x) => x.kind === "거래명세서 요청") ? ` <span class="chip on">요청 초안 만듦</span>` : ` <span class="mut">— [정형 회신 초안도 만들기]를 켜고 정리하면 요청 초안이 생깁니다</span>`) + `</li>`);
  if (d.statements.received.length) todo.push(`<li>📄 ${sw} 거래명세서 받은 업체: ${d.statements.received.map(esc).join(", ")}</li>`);
  if (d.followups.length) todo.push(`<li><b>⏳ 답이 안 온 요청 ${d.followups.length}건</b> — 아래 표에서 골라 재요청 초안을 만드세요</li>`);
  if (d.drafts.length) todo.push(`<li>✉ 만든 초안 ${d.drafts.length}통: ${d.drafts.map((x) => `${esc(x.kind)}(${esc(x.to)})`).join(", ")} — Outlook 임시 보관함에서 확인하고 보내세요</li>`);
  const etc = d.mails.filter((m) => m.type === "etc").length;
  if (etc) todo.push(`<li class="mut">분류 안 된 메일 ${etc}통 (아래 표 '기타')</li>`);
  $("tdTodo").innerHTML = todo.length ? `<ul style="margin:0;padding-left:20px">${todo.join("")}</ul>` : `<div class="hint">처리할 일이 없습니다.</div>`;

  // 답 안 온 요청
  $("tdFuInfo").textContent = `${d.followups.length}건` + (d.waiting ? ` · 오늘 보낸 요청 ${d.waiting}건은 내일까지 기다림` : "");
  $("tdFu").innerHTML = d.followups.length ? `<table class="grid"><tr><th><input type="checkbox" id="tdFuAll"></th><th>보낸 때</th><th>지남</th><th>받는 사람</th><th>제목</th><th>보낸 내용(앞부분)</th></tr>` +
    d.followups.map((x, i) => `<tr><td class="c"><input type="checkbox" data-fu="${i}"></td><td>${esc(x.sent.slice(5))}</td><td class="c">${x.age_workdays}일</td><td>${esc(x.to)}</td><td>${esc(x.subject)}</td><td style="white-space:normal;max-width:420px" class="mut">${esc(x.snippet)}</td></tr>`).join("") + `</table>`
    : `<div class="hint">답이 안 온 요청이 없습니다.</div>`;
  const all = $("tdFuAll"); if (all) all.addEventListener("change", () => document.querySelectorAll("[data-fu]").forEach((c) => (c.checked = all.checked)));

  // 받은 메일
  const ms = d.mails.filter((m) => !TD.filter || m.type === TD.filter);
  $("tdMails").innerHTML = `<table class="grid"><tr><th>받은 때</th><th>종류</th><th>보낸 곳</th><th>제목</th><th>저장한 첨부</th></tr>` +
    ms.map((m) => `<tr><td>${esc(m.received.slice(5))}</td><td>${esc(tdLabel(m.type))}</td><td>${esc(m.vendor)}</td><td style="white-space:normal;min-width:260px">${esc(m.subject)}</td><td>` +
      m.files.map((f) => `<button type="button" class="sm" data-open="${esc(f.id)}" title="이 PC에서 파일 열기">📂</button> ${esc(f.name)} ${tdGoLink(m, f)}`).join("<br>") + `</td></tr>`).join("") + `</table>`;
  $("tdMails").querySelectorAll("[data-open]").forEach((b) => b.addEventListener("click", () => tdOpen(b.dataset.open)));
}
async function tdOpen(id) {
  try { await ibApi("/api/inbox/open", { id: id || "" }); toast("📂 이 PC에서 열었습니다"); } catch (e) { toast("⚠ " + (e.message || e)); }
}
async function tdFollowup() {
  const sel = [...document.querySelectorAll("[data-fu]:checked")].map((c) => TD.data.followups[+c.dataset.fu]);
  if (!sel.length) { toast("재요청할 메일을 먼저 고르세요"); return; }
  const btn = $("btnFu"); btn.disabled = true;
  try {
    const j = await ibApi("/api/inbox/followup", { items: sel.map((x) => ({ key: x.key, subject: x.subject, lang: x.lang })) });
    toast(`✅ 재요청 초안 ${j.results.filter((r) => r.ok).length}통을 Outlook 임시 보관함에 넣었습니다. 확인하고 보내세요.`);
  } catch (e) { alert("초안을 만들지 못했습니다: " + (e.message || e)); }
  finally { btn.disabled = false; }
}
function initToday() {
  $("tdDrafts").checked = localStorage.getItem(TD_DRAFT_KEY) !== "0";
  $("tdDrafts").addEventListener("change", () => localStorage.setItem(TD_DRAFT_KEY, $("tdDrafts").checked ? "1" : "0"));
  $("btnRun").addEventListener("click", () => tdRun(0));
  $("btnRun3").addEventListener("click", () => tdRun(3));
  $("btnReload").addEventListener("click", tdLoad);
  $("btnFolder").addEventListener("click", () => tdOpen(""));
  $("btnFu").addEventListener("click", tdFollowup);
  tdLoad();
}
