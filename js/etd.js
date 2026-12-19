/* ETD 바뀐 것 보기 (etd.html, 2026-12-19)
   - 전(지난주) 리스트와 후(이번 주) 리스트의 「선박」 시트를 ETD 날짜별로 견준다.
   - 리스트는 weeklist/history 기록에서 고르거나 엑셀을 직접 넣는다. 기본은 가장 최근 기록 두 개.
   - 품목 구분은 이번(후) 리스트의 첫 ETD부터 따진다(전 리스트에 없던 뒤쪽 ETD는 0으로 봄).
     그보다 앞선 전 리스트의 ETD(이미 나간 주)는 「지난 ETD」로 따로 적기만 한다. */
"use strict";
const E = { A: null, B: null, recs: [], etd: "", kind: "", rows: [] };
const DOW = "일월화수목금토";
const kd = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const lab = (k) => { const d = new Date(k + "T00:00:00"); return `${d.getMonth() + 1}/${d.getDate()}(${DOW[d.getDay()]})`; };
const f0 = (n) => (n ? Math.round(n).toLocaleString() : n === 0 ? "0" : "");
const hk = (v) => String(v ?? "").replace(/\s+/g, "").toUpperCase();
const num = (v) => { const n = typeof v === "number" ? v : parseFloat(String(v ?? "").replace(/,/g, "")); return isFinite(n) ? n : 0; };

/* 선박 시트 읽기 → { name, etds:[key], items: Map(FAC|CD → {fac,cd,mk,nm,v,q:{key:qty}}) } */
function parseList(buf, name) {
  const wb = XLSX.read(buf, { type: "array", cellDates: true });
  const names = [...wb.SheetNames].sort((a, b) => (/선박/.test(b) ? 1 : 0) - (/선박/.test(a) ? 1 : 0));
  for (const sn of names) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: null, raw: true });
    const hi = rows.slice(0, 15).findIndex((r) => { const h = (r || []).map(hk); return h.includes("ITEMCD") && h.includes("MAKER") && h.some((c) => c.startsWith("ETD")); });
    if (hi < 0) continue;
    const h = rows[hi].map(hk), c = (n) => h.indexOf(n);
    const ec = h.map((x, i) => (x.startsWith("ETD") ? [i, WeekFile.etdDate(rows[hi][i])] : null)).filter((x) => x && x[1]).map(([i, d]) => [i, kd(d)]);
    const vc = h.findIndex((x) => x.startsWith("거래처명")), nc = c("ITEMNM") >= 0 ? c("ITEMNM") : c("PARTNAME");
    const items = new Map();
    for (const r of rows.slice(hi + 1)) {
      if (!r || !String(r[c("ITEMCD")] ?? "").trim()) continue;
      const fac = String(r[c("FAC")] ?? "").trim(), cd = String(r[c("ITEMCD")]).trim(), k = `${fac}|${cd}`;
      const it = items.get(k) || { fac, cd, mk: String(r[c("MAKER")] ?? "").trim(), nm: nc >= 0 ? String(r[nc] ?? "").trim() : "", v: vc >= 0 ? String(r[vc] ?? "").trim() : "", q: {} };
      for (const [i, key] of ec) { const n = num(r[i]); if (n) it.q[key] = (it.q[key] || 0) + n; }
      items.set(k, it);
    }
    return { name, sheet: sn, etds: ec.map((x) => x[1]), items };
  }
  throw new Error("선박 시트(ITEM CD·MAKER·ETD 칸)를 찾지 못했습니다");
}

/* 품목별 비교: 이번 리스트 첫 ETD부터 */
function compare(A, B) {
  const start = [...B.etds].sort()[0] || "";
  const common = [...new Set([...A.etds, ...B.etds])].filter((k) => k >= start).sort();
  const out = [];
  for (const k of new Set([...A.items.keys(), ...B.items.keys()])) {
    const a = A.items.get(k), b = B.items.get(k), r = b || a;
    const qa = {}, qb = {}; let sa = 0, sb = 0;
    for (const e of common) { const x = (a && a.q[e]) || 0, y = (b && b.q[e]) || 0; if (x) { qa[e] = x; sa += x; } if (y) { qb[e] = y; sb += y; } }
    const same = common.every((e) => (qa[e] || 0) === (qb[e] || 0));
    const past = a ? A.etds.filter((e) => !common.includes(e) && a.q[e]).map((e) => `${lab(e)} ${f0(a.q[e])}`) : [];
    if (same) continue;
    const first = (q) => common.find((e) => q[e]);
    const fa = first(qa), fb = first(qb);
    let kind;
    if (!sa) kind = "new";
    else if (!sb) kind = "gone";
    else if (sa === sb) kind = fb > fa ? "late" : fb < fa ? "early" : (wavg(qb) > wavg(qa) ? "late" : "early");
    else kind = sb > sa ? "more" : "less";
    out.push({ kind, fac: r.fac, cd: r.cd, mk: r.mk, nm: r.nm, v: (b && b.v) || (a && a.v) || "", qa, qb, sa, sb, fa, fb, past,
      inA: !!a, inB: !!b });
  }
  const order = { late: 0, early: 1, less: 2, more: 3, gone: 4, new: 5 };
  return { common, rows: out.sort((x, y) => order[x.kind] - order[y.kind] || x.fac.localeCompare(y.fac) || x.cd.localeCompare(y.cd)) };
}
function wavg(q) { let s = 0, w = 0; for (const [e, n] of Object.entries(q)) { s += new Date(e).getTime() * n; w += n; } return w ? s / w : 0; }
const KIND = { late: "미뤄짐", early: "당겨짐", less: "줄어듦", more: "늘어남", gone: "없어짐", new: "새로 생김" };
const qtxt = (q) => Object.keys(q).sort().map((e) => `${lab(e)} ${f0(q[e])}`).join(" · ") || "없음";
function why(r) {
  const s = [];
  if (r.kind === "late" || r.kind === "early") s.push(r.fa === r.fb ? `일부를 ${r.kind === "late" ? "뒤" : "앞"} ETD로` : `${r.fa ? lab(r.fa) : "-"} → ${r.fb ? lab(r.fb) : "-"}`);
  else if (r.fa && r.fb && r.fa !== r.fb) s.push(`첫 ETD ${lab(r.fa)} → ${lab(r.fb)}`);
  if (r.kind === "gone" && !r.inB) s.push("이번 리스트에 품목 없음");
  if (r.kind === "new" && !r.inA) s.push("지난 리스트에 없던 품목");
  if (r.past.length) s.push(`지난 ETD: ${r.past.join(", ")}`);
  return s.join(" / ");
}

function render() {
  const A = E.A, B = E.B;
  if (!A || !B) { $("outSum").style.display = $("outItems").style.display = "none"; return; }
  const all = [...new Set([...A.etds, ...B.etds])].sort();
  const tot = (L, e) => { let q = 0, n = 0; for (const it of L.items.values()) if (it.q[e]) { q += it.q[e]; n++; } return [q, n]; };
  $("etdSum").innerHTML = `<tr><th>ETD</th><th class="n">전 수량</th><th class="n">전 품목</th><th class="n">후 수량</th><th class="n">후 품목</th><th class="n">차이</th><th>메모</th></tr>`
    + all.map((e) => {
      const inA = A.etds.includes(e), inB = B.etds.includes(e), [qa, na] = tot(A, e), [qb, nb] = tot(B, e), d = qb - qa;
      const memo = inA && !inB ? (e < B.etds[0] ? "지난 ETD (이번 리스트엔 없음)" : "이번 리스트에 없는 ETD") : !inA && inB ? "새로 열린 ETD (지난 리스트엔 없음)" : "";
      return `<tr data-e="${e}" class="${E.etd === e ? "on" : ""} ${inA && !inB ? "past" : ""}"><td><b>${lab(e)}</b></td><td class="n">${inA ? f0(qa) : "-"}</td><td class="n">${inA ? na : "-"}</td><td class="n">${inB ? f0(qb) : "-"}</td><td class="n">${inB ? nb : "-"}</td><td class="n ${inA && inB ? (d > 0 ? "up" : d < 0 ? "dn" : "") : ""}">${inA && inB && d ? (d > 0 ? "+" : "") + f0(d) : ""}</td><td>${memo}</td></tr>`;
    }).join("");
  $("etdSum").querySelectorAll("tr[data-e]").forEach((tr) => (tr.onclick = () => { E.etd = E.etd === tr.dataset.e ? "" : tr.dataset.e; render(); }));
  $("outSum").style.display = "";

  const { common, rows } = compare(A, B); E.rows = rows;
  const facs = [...new Set(rows.map((r) => r.fac))].sort(), keepF = $("fFac").value;
  $("fFac").innerHTML = `<option value="">모든 공장</option>` + facs.map((f) => `<option ${f === keepF ? "selected" : ""}>${esc(f)}</option>`).join("");
  const q = $("fQ").value.trim().toUpperCase(), fac = $("fFac").value, e = E.etd;
  const base = rows.filter((r) => (!fac || r.fac === fac) && (!q || `${r.cd} ${r.nm} ${r.v} ${r.mk}`.toUpperCase().includes(q))
    && (!e || r.qa[e] || r.qb[e] ));
  const cnt = {}; base.forEach((r) => (cnt[r.kind] = (cnt[r.kind] || 0) + 1));
  $("kinds").innerHTML = `<button class="sm ${E.kind ? "" : "on"}" data-k="">전체 ${base.length}</button>` + Object.keys(KIND).filter((k) => cnt[k]).map((k) => `<button class="sm ${E.kind === k ? "on" : ""}" data-k="${k}">${KIND[k]} ${cnt[k]}</button>`).join("");
  $("kinds").querySelectorAll("button").forEach((b) => (b.onclick = () => { E.kind = b.dataset.k; render(); }));
  const shown = base.filter((r) => !E.kind || r.kind === E.kind);
  $("itSum").textContent = `${A.name} → ${B.name} · 견준 ETD ${common.map(lab).join(", ") || "없음"}${e ? ` · ${lab(e)}만` : ""}`;
  $("btnAllEtd").style.display = e ? "" : "none";
  const dq = (r) => (e ? [(r.qa[e] || 0), (r.qb[e] || 0)] : [r.sa, r.sb]);
  $("itTbl").innerHTML = `<tr><th>구분</th><th>FAC</th><th>ITEM CD</th><th>품목명</th><th>업체</th><th class="n">${e ? lab(e) + " 전" : "전 합"}</th><th class="n">${e ? lab(e) + " 후" : "후 합"}</th><th class="n">차이</th><th>전 ETD별</th><th>후 ETD별</th><th>바뀐 내용</th></tr>`
    + shown.map((r) => { const [x, y] = dq(r), d = y - x; return `<tr><td><span class="kind k-${r.kind}">${KIND[r.kind]}</span></td><td>${esc(r.fac)}</td><td>${esc(r.cd)}</td><td>${esc(r.nm)}</td><td>${esc(r.v)}</td><td class="n">${f0(x)}</td><td class="n">${f0(y)}</td><td class="n ${d > 0 ? "up" : d < 0 ? "dn" : ""}">${d ? (d > 0 ? "+" : "") + f0(d) : ""}</td><td>${esc(qtxt(r.qa))}</td><td>${esc(qtxt(r.qb))}</td><td>${esc(why(r))}</td></tr>`; }).join("")
    + (shown.length ? "" : `<tr><td colspan="11" class="hint">바뀐 품목이 없습니다.</td></tr>`);
  $("outItems").style.display = "";
  $("btnXls").onclick = () => {
    const aoa = [["구분", "FAC", "ITEM CD", "MAKER", "품목명", "업체", e ? `${lab(e)} 전` : "전 합", e ? `${lab(e)} 후` : "후 합", "차이", "전 ETD별", "후 ETD별", "바뀐 내용"]]
      .concat(shown.map((r) => { const [x, y] = dq(r); return [KIND[r.kind], r.fac, r.cd, r.mk, r.nm, r.v, x, y, y - x, qtxt(r.qa), qtxt(r.qb), why(r)]; }));
    const sum = [["ETD", "전 수량", "후 수량", "차이"]].concat(all.map((x) => { const [qa] = tot(A, x), [qb] = tot(B, x); return [lab(x), A.etds.includes(x) ? qa : "", B.etds.includes(x) ? qb : "", A.etds.includes(x) && B.etds.includes(x) ? qb - qa : ""]; }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), "품목별 바뀐 것");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sum), "ETD별 수량");
    XLSX.writeFile(wb, `ETD 비교 (${A.name.replace(/\.xls[xm]?$/i, "")} → ${B.name.replace(/\.xls[xm]?$/i, "")}).xlsx`);
  };
}

/* ---- 리스트 넣기 ---- */
async function useFile(slot, file) {
  try { E[slot] = parseList(await file.arrayBuffer(), file.name); $(`n${slot}`).textContent = `— ${file.name}`; $("loadMsg").textContent = ""; }
  catch (e) { E[slot] = null; $("loadMsg").textContent = `⚠ ${file.name}: ${e.message || e}`; }
  E.etd = ""; render();
}
async function useRec(slot, wk) {
  const x = E.recs.find((r) => r.wk === wk); if (!x) { E[slot] = null; render(); return; }
  $("loadMsg").textContent = `「${x.name}」 받는 중…`;
  try { await useFile(slot, await WeekFile.recordFile(x)); } catch (e) { $("loadMsg").textContent = `⚠ ${e.message || e}`; }
}
function bindDrop(slot) {
  const d = $(`d${slot}`), f = $(`f${slot}`);
  d.onclick = () => f.click(); d.ondragover = (e) => e.preventDefault();
  d.ondrop = (e) => { e.preventDefault(); if (e.dataTransfer.files[0]) { $(`sel${slot}`).value = ""; useFile(slot, e.dataTransfer.files[0]); } };
  f.onchange = () => { if (f.files[0]) { $(`sel${slot}`).value = ""; useFile(slot, f.files[0]); } f.value = ""; };
  $(`sel${slot}`).onchange = () => useRec(slot, $(`sel${slot}`).value);
}
async function loadRecs(pick) {
  E.recs = await WeekFile.records();
  const opt = `<option value="">— 기록에서 고르기 —</option>` + E.recs.map((r) => `<option value="${esc(r.wk)}">${esc(r.name)} (${lab(r.wk)} 주)</option>`).join("");
  ["A", "B"].forEach((s) => { const keep = $(`sel${s}`).value; $(`sel${s}`).innerHTML = opt; $(`sel${s}`).value = keep; });
  $("recTbl").innerHTML = `<tr><th>주(월요일)</th><th>파일</th><th>올린 때</th></tr>` + (E.recs.map((r) => `<tr><td>${lab(r.wk)}</td><td>${esc(r.name)}</td><td>${WeekFile.stamp(r.at)}</td></tr>`).join("") || `<tr><td colspan="3" class="hint">아직 기록이 없습니다.</td></tr>`);
  if (pick && E.recs.length >= 2 && !E.A && !E.B) { $("selB").value = E.recs[0].wk; $("selA").value = E.recs[1].wk; await useRec("B", E.recs[0].wk); await useRec("A", E.recs[1].wk); }
  else if (pick && E.recs.length === 1 && !E.B) { $("selB").value = E.recs[0].wk; await useRec("B", E.recs[0].wk); $("loadMsg").textContent = "기록이 하나뿐입니다. 전(지난주) 리스트를 고르거나 넣어 주세요."; }
}
function askKey() {
  const v = prompt("GitHub 열쇠(토큰)를 붙여 넣어 주세요. 이 PC 브라우저에만 저장됩니다.\n만드는 곳: github.com → Settings → Developer settings → Fine-grained tokens\n(저장소 shipment_mailer- 만, Contents: Read and write)", "");
  if (v == null) return false; WeekFile.token(v.trim()); return !!v.trim();
}
function bindRec() {
  if (new URLSearchParams(location.search).get("who") === "kim") { $("recBtns").style.display = "none"; return; }
  $("btnKey").onclick = askKey;
  $("btnRec").onclick = () => { if (!WeekFile.token() && !askKey()) return; $("recFiles").value = ""; $("recFiles").click(); };
  $("recFiles").onchange = async (ev) => {
    const files = [...ev.target.files]; if (!files.length) return;
    const plan = []; for (const f of files) plan.push([f, await WeekFile.listWk(f)]);
    if (!confirm("이렇게 기록으로 올릴까요?\n" + plan.map(([f, wk]) => `· ${f.name} → ${lab(wk)} 주`).join("\n"))) return;
    const b = $("btnRec"); b.disabled = true;
    try {
      for (const [i, [f, wk]] of plan.entries()) { b.textContent = `올리는 중… (${i + 1}/${plan.length})`; await WeekFile.record(f, wk); }
      toast(`${plan.length}개를 기록으로 올렸습니다. 1~2분 뒤 목록에 보입니다.`);
      // 올린 파일은 바로 비교에 쓸 수 있게 넣어 둔다 (최근 주가 후)
      const s = [...plan].sort((x, y) => (x[1] < y[1] ? 1 : -1));
      if (s[0]) await useFile("B", s[0][0]); if (s[1]) await useFile("A", s[1][0]);
    } catch (e) { console.error(e); toast(String(e.message || e)); }
    finally { b.disabled = false; b.textContent = "📂 리스트 파일을 기록으로 올리기"; setTimeout(() => loadRecs(false), 1500); }
  };
}
function initEtd() {
  if (!window.WeekFile || typeof XLSX === "undefined") return setTimeout(initEtd, 100);
  bindDrop("A"); bindDrop("B"); bindRec();
  $("fFac").onchange = render; $("fQ").oninput = render; $("btnAllEtd").onclick = () => { E.etd = ""; render(); };
  loadRecs(true);
}
if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", initEtd); else initEtd();
