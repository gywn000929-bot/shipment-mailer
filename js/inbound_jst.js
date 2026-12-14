/* 입고 파일 만들기 — JST 출하 리스트 붙여넣기
   JST가 메일로 보내는 「출하_디이텍」 표(CODE | JST NAME | 客先 | 날짜 수량)를 그대로 복사해 붙여넣으면
   JST 8자리 CODE → 대아 ITEM CD(M코드)·ITEM NM으로 바꿔 입고 파일 목록에 한 업체(JST)로 넣는다.
   - 코드표: js/jst_codes.js (jst_코드.xlsx). 화면에서 새 코드표 엑셀을 넣으면 이 PC(localStorage)가 기억해 먼저 쓴다.
   - 수량 칸이 "84000미정"처럼 숫자+글자면 요청 수량은 숫자, 입고수량은 비워 두고 경고한다(확정 수량을 적어야 함).
   - 맨 아래 합계 줄(코드 없음)과 머리글 줄은 건너뛴다. */
"use strict";
const LS_JST = "inb_jst_codes_v1";

function jstCodes() { const saved = store.get(LS_JST, null); return saved && saved.map ? saved.map : JST_CODES; }
const jstKey = (v) => clean(v).replace(/\s+/g, "");

// 붙여넣은 글 → [{code, name, raw, qty, tbd}] · 날짜 머리글(2026.12.15)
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

function jstVendor() {
  const name = (typeof matchAlias === "function" && matchAlias("JST")) || (CONFIG.vendors["JST"] ? "JST" : "");
  return name || "JST";
}

function addJstPaste() {
  const { date, rows } = parseJstPaste($("jstPaste").value);
  if (!rows.length) { toast("JST CODE(8자리 숫자)로 시작하는 줄을 찾지 못했습니다. 메일의 표를 CODE부터 수량까지 복사해 붙여넣어 주세요."); return; }
  const map = jstCodes(), fac = $("jstFac").value, miss = [], noCd = [], tbd = [];
  const out = rows.map((r) => {
    const hit = map[jstKey(r.code)];
    if (!hit) miss.push(`${r.code} ${r.name}`); else if (!hit[0]) noCd.push(`${r.code} ${hit[1] || r.name}`);
    if (r.tbd) tbd.push(`${r.code} ${r.name} (${r.raw})`);
    return { fac, cd: hit ? hit[0] : "", maker: "JST", nm: hit ? hit[1] || r.name : r.name, req: r.qty, recv: r.tbd ? null : r.qty, jst: r.code };
  });
  const vendor = jstVendor(), etd = date || ($("inDate").value || fmtDate(new Date())).replace(/-/g, ".");
  INB.items.push({ id: inbSeq++, file: "JST 출하 리스트(붙여넣기)", vendor, code: codeOf(vendor), etd, rows: out, open: true,
    note: [miss.length && `코드표에 없는 CODE ${miss.length}개: ${miss.join(", ")} → ITEM CD가 비어 있습니다`,
           noCd.length && `코드표에 M코드가 비어 있는 CODE: ${noCd.join(", ")}`,
           tbd.length && `수량 미정: ${tbd.join(", ")} → 입고수량 칸을 비워 두었습니다. 확정 수량을 적어 주세요`].filter(Boolean) });
  const total = out.reduce((s, r) => s + (r.recv || 0), 0), tbdSum = out.filter((r) => r.recv == null).reduce((s, r) => s + r.req, 0);
  $("jstMsg").innerHTML = `<b>${out.length}줄</b> 넣음 · 확정 합계 ${fmtNum(total)}${tbdSum ? ` (미정 ${fmtNum(tbdSum)} 별도)` : ""} · 공장 ${esc(fac)} · 업체 ${esc(vendor)}${miss.length + noCd.length ? ` · <span class="warn">M코드 못 찾음 ${miss.length + noCd.length}</span>` : ""}${tbd.length ? ` · <span class="warn">미정 ${tbd.length}</span>` : ""} — 아래 목록에서 확인하고 받기`;
  renderInbound();
}

async function loadJstCodeFile(f) {
  try {
    const wb = XLSX.read(await f.arrayBuffer(), { type: "array" }), map = {};
    for (const sn of wb.SheetNames) {
      const rows = sheetRows(wb, sn);
      for (let h = 0; h < Math.min(10, rows.length); h++) {
        const hd = (rows[h] || []).map((c) => clean(c).replace(/\s+/g, "").toUpperCase()), cCd = hd.indexOf("ITEMCD"), cCode = hd.indexOf("CODE"), cNm = hd.indexOf("ITEMNM");
        if (cCode < 0 || cCd < 0) continue;
        for (let i = h + 1; i < rows.length; i++) { const r = rows[i] || [], k = jstKey(r[cCode]); if (k) map[k] = [jstKey(r[cCd]), clean(r[cNm]).replace(/\s+/g, " ")]; }
        break;
      }
      if (Object.keys(map).length) break;
    }
    if (!Object.keys(map).length) { toast(`${f.name}: ITEM CD / CODE 열을 찾지 못했습니다`); return; }
    store.set(LS_JST, { name: f.name, at: fmtDate(new Date()), map });
    toast(`JST 코드표 ${Object.keys(map).length}개를 이 PC에 저장했습니다`);
  } catch (e) { console.error(e); toast(`${f.name}: 읽지 못했습니다 (${e.message || e})`); }
  jstInfo();
}
function jstInfo() {
  const saved = store.get(LS_JST, null);
  $("jstCodeInfo").textContent = saved && saved.map ? `코드표: ${saved.name} (${saved.at}, ${Object.keys(saved.map).length}개 · 이 PC에 저장됨)` : `코드표: 기본 (${Object.keys(JST_CODES).length}개)`;
  $("btnJstReset").style.display = saved ? "" : "none";
}
function bindJst() {
  $("btnJstAdd").onclick = addJstPaste;
  $("btnJstClear").onclick = () => { $("jstPaste").value = ""; $("jstMsg").textContent = ""; };
  $("jstCodeFile").addEventListener("change", (e) => { const f = e.target.files[0]; if (f) loadJstCodeFile(f); e.target.value = ""; });
  $("btnJstCode").onclick = () => $("jstCodeFile").click();
  $("btnJstReset").onclick = () => { try { localStorage.removeItem(LS_JST); } catch {} jstInfo(); toast("기본 JST 코드표로 돌아갔습니다"); };
  jstInfo();
}
