/* 입고 파일: 메일 본문 표로 회신하는 업체 → 업체 회신 메일의 표를 붙여넣으면 입고 목록에 넣는다.
   - 표는 우리가 보낸 출하 요청 표 모양 그대로 온다(선박: Fac·ITEM CD·MAKER·ITEM NM·ETD…, 에어: FAC·Item cd·Maker·Part Name·수량·NEED ETD).
     업체는 여기에 출하·입고 수량 칸을 더하거나 숫자를 적어 보낸다.
   - 아웃룩에서 복사하면 HTML 표가 같이 오므로 그걸 먼저 쓰고, 없으면 탭으로 나뉜 글자를 쓴다. 표가 둘(선박·에어)이면 둘 다 넣는다.
   - 입고수량 칸은 머리글(입고·출하·회신·확정·가능·납품…)로 찾고, 못 찾으면 비워 둔다. 「입고수량 칸」에서 직접 고를 수 있다.
   - 공장·품명이 빠진 줄은 이 PC에 보관한 이번 주 리스트(weekfile.js)로 채운다. 인터넷으로 나가는 것 없음 */
"use strict";
const BP_BODY_VENDORS = ["필룩스", "대아산업", "번영하이테크", "성우실업", "위성단자", "태양단자"];   // 엑셀 대신 메일 본문 표로 회신하는 업체 (사용자 확인 2026-12-17)
const BP = { tables: [], text: "" };
const bpKey = (s) => String(s == null ? "" : s).replace(/\u00a0/g, " ").replace(/\s+/g, "").toUpperCase();
const BP_RECV = /입고|출하|회신|확정|가능|납품|SHIP|DELIV|CONFIRM|REPLY/i;

// 붙여넣은 내용 → 표 여러 개 (표 = 줄 배열, 줄 = 칸 글자 배열)
function bpTables(html, text) {
  const cellTxt = (el) => el.textContent.replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
  if (html && /<t[dh][\s>]/i.test(html)) {
    const doc = new DOMParser().parseFromString(html, "text/html");
    const all = [...doc.querySelectorAll("table")];
    // 표 안에 표가 있으면 안쪽 표만 (머리글 ITEM CD 가 든 가장 안쪽)
    const inner = all.filter((t) => !t.querySelector("table") && [...t.rows].some((r) => [...r.cells].some((c) => bpKey(cellTxt(c)) === "ITEMCD")));
    const use = inner.length ? inner : all.filter((t) => !t.querySelector("table"));
    const out = use.map((t) => [...t.rows].map((r) => [...r.cells].map(cellTxt)));
    if (out.some((t) => t.length)) return out;
  }
  const lines = String(text || "").replace(/\u00a0/g, " ").split(/\r?\n/).filter((l) => l.trim());
  return lines.length ? [lines.map((l) => l.split("\t").map((c) => c.trim()))] : [];
}
// 표 → 머리글(ITEM CD 가 있는 줄)마다 한 덩어리. 한 표에 선박·에어가 이어 붙어 있어도 나눈다
function bpBlocks(tables) {
  const out = [];
  for (const t of tables) {
    let cur = null;
    for (const r of t) {
      const K = r.map(bpKey);
      if (K.includes("ITEMCD")) { cur = { hdr: r, rows: [] }; out.push(cur); continue; }
      if (cur && r.some((c) => clean(c))) cur.rows.push(r);
    }
  }
  return out.map((b) => ({ ...b, col: bpCols(b.hdr, b.rows) })).filter((b) => b.col.cd >= 0 && b.rows.some((r) => clean(r[b.col.cd])));
}
const bpNumeric = (rows, j) => rows.some((r) => /\d/.test(String(r[j] || "")) && toNum(r[j]) !== 0) || rows.every((r) => /^[\d,.\s]*$/.test(String(r[j] || "")));
function bpCols(hdr, rows) {
  const K = hdr.map(bpKey), find = (f) => K.findIndex(f);
  const c = { fac: find((k) => k === "FAC"), cd: find((k) => k === "ITEMCD"), mk: find((k) => k === "MAKER"),
    nm: find((k) => ["ITEMNM", "PARTNAME", "품명", "품목명"].includes(k)), need: find((k) => k === "NEEDETD") };
  const fixed = new Set([c.fac, c.cd, c.mk, c.nm, c.need].filter((x) => x >= 0));
  // 요청 수량: 첫 ETD 칸(선박) → 요청 수량 칸(에어: Purchase request 등) → 품목 칸 다음의 첫 숫자 칸
  c.req = find((k) => k.startsWith("ETD"));
  if (c.req < 0) c.req = find((k, j) => !fixed.has(j) && /REQUEST|요청|^QTY$|^수량$/.test(k) && !BP_RECV.test(k));
  if (c.req < 0) { const from = Math.max(c.cd, c.mk, c.nm) + 1; for (let j = from; j < hdr.length; j++) if (!fixed.has(j) && bpNumeric(rows, j)) { c.req = j; break; } }
  // 입고수량: "입고수량" 칸 → 입고·출하·회신… 이 든 칸(요청 칸·ETD 칸 제외, 뒤쪽 것 우선)
  c.recv = K.indexOf("입고수량");
  if (c.recv < 0) for (let j = hdr.length - 1; j >= 0; j--) if (j !== c.req && !fixed.has(j) && !K[j].startsWith("ETD") && BP_RECV.test(hdr[j])) { c.recv = j; break; }
  return c;
}
// 이번 주 리스트(보관한 것) → ITEM CD 별 공장·품명·업체
async function bpListMap() {
  const m = {};
  try {
    const f = window.WeekFile && (await WeekFile.load()); if (!f) return m;
    const wb = XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true });
    for (const sn of wb.SheetNames) {
      const rows = sheetRows(wb, sn);
      for (let h = 0; h < Math.min(15, rows.length); h++) {
        const K = (rows[h] || []).map(bpKey), cCd = K.indexOf("ITEMCD"), cFac = K.indexOf("FAC");
        if (cCd < 0 || cFac < 0) continue;
        const cNm = K.findIndex((k) => k === "ITEMNM" || k === "PARTNAME"), cMk = K.indexOf("MAKER"), cV = K.findIndex((k) => VCOLS.includes(k));
        for (let i = h + 1; i < rows.length; i++) {
          const r = rows[i] || [], cd = bpKey(r[cCd]); if (!cd) continue;
          (m[cd] = m[cd] || []).push({ fac: bpKey(r[cFac]), nm: clean(r[cNm]), maker: clean(r[cMk]), vendor: cV >= 0 ? matchAlias(clean(r[cV])) : "" });
        }
        break;
      }
    }
  } catch (e) { console.error(e); }
  return m;
}
// 붙여넣은 품목으로 업체 짐작: 품목지정 → MAKER → 이번 주 리스트의 업체 칸, 가장 많이 나온 업체
function bpGuessVendor(blocks, list) {
  const n = {};
  for (const b of blocks) for (const r of b.rows) {
    const cd = clean(r[b.col.cd]), mk = b.col.mk >= 0 ? clean(r[b.col.mk]).toUpperCase() : "";
    const v = (CONFIG.itemMap && CONFIG.itemMap[norm(cd)]) || (mk && CONFIG.makerMap[mk]) || ((list[bpKey(cd)] || []).find((x) => x.vendor) || {}).vendor;
    if (v) n[v] = (n[v] || 0) + 1;
  }
  return Object.entries(n).sort((a, b) => b[1] - a[1])[0]?.[0] || "";
}
function bpRecvCol(b) {   // 「입고수량 칸」에서 고른 머리글이 이 덩어리에 있으면 그 칸, 아니면 자동
  const pick = $("bpCol").value;
  if (pick === "-") return -1;
  if (pick) { const j = b.hdr.map(bpKey).indexOf(pick); if (j >= 0) return j; }
  return b.col.recv;
}
function bpRead() {
  if (bpKey($("bpPaste").value) !== bpKey(BP.text)) BP.tables = bpTables("", $("bpPaste").value);   // 손으로 고쳤으면 글자로 다시 읽기
  BP.text = $("bpPaste").value;
  return bpBlocks(BP.tables);
}
function bpPreview() {
  const blocks = bpRead(), sel = $("bpCol"), keep = sel.value;
  const names = [...new Set(blocks.flatMap((b) => b.hdr.filter((h, j) => clean(h) && ![b.col.fac, b.col.cd, b.col.mk, b.col.nm].includes(j)).map(clean)))];
  sel.innerHTML = `<option value="">자동으로 찾기</option><option value="-">(없음 — 비워 두고 직접 적기)</option>` + names.map((h) => `<option value="${esc(bpKey(h))}">${esc(h)}</option>`).join("");
  if ([...sel.options].some((o) => o.value === keep)) sel.value = keep;
  if (!blocks.length) { $("bpMsg").innerHTML = BP.text.trim() ? `<span class="warn">ITEM CD 머리글이 있는 표를 찾지 못했습니다. 메일의 표를 머리줄(Fac · ITEM CD …)부터 마지막 줄까지 복사해 붙여넣어 주세요.</span>` : ""; return blocks; }
  $("bpMsg").innerHTML = blocks.map((b, i) => { const j = bpRecvCol(b); return `표 ${i + 1}: <b>${b.rows.filter((r) => clean(r[b.col.cd])).length}줄</b> · 요청 수량 「${esc(clean(b.hdr[b.col.req]) || "못 찾음")}」 · 입고수량 ${j >= 0 ? `「${esc(clean(b.hdr[j]))}」 칸` : `<span class="warn">칸 없음 → 비워 둠</span>`}`; }).join("<br>");
  return blocks;
}
async function addBodyPaste() {
  const blocks = bpPreview();
  if (!blocks.length) { toast("ITEM CD 머리글이 있는 표를 찾지 못했습니다."); return; }
  const list = await bpListMap();
  let vendor = $("bpVendor").value;
  if (!vendor) { vendor = bpGuessVendor(blocks, list); if (vendor) $("bpVendor").value = vendor; }
  let added = 0;
  for (const b of blocks) {
    const c = b.col, jr = bpRecvCol(b), fill = [], odd = [];
    const rows = b.rows.filter((r) => clean(r[c.cd])).map((r) => {
      const cd = clean(r[c.cd]), hit = list[bpKey(cd)] || [], facs = [...new Set(hit.map((x) => x.fac).filter(Boolean))];
      let fac = c.fac >= 0 ? bpKey(r[c.fac]) : "", nm = c.nm >= 0 ? clean(r[c.nm]) : "";
      if (!fac && facs.length === 1) { fac = facs[0]; fill.push(cd); }
      if (!nm && hit[0] && hit[0].nm) nm = hit[0].nm;
      const raw = jr >= 0 ? clean(r[jr]) : "", recv = raw === "" || !/\d/.test(raw) ? null : toNum(raw);
      if (raw && recv == null) odd.push(`${nm || cd} (${raw})`);
      return { fac, cd, maker: c.mk >= 0 ? clean(r[c.mk]) : (hit[0] || {}).maker || "", nm, req: c.req >= 0 ? toNum(r[c.req]) : 0, recv };
    });
    const hReq = clean(b.hdr[c.req]), need = c.need >= 0 ? clean((b.rows.find((r) => clean(r[c.need])) || [])[c.need]) : "";
    const etd = /^ETD/i.test(hReq) ? hReq : need ? `ETD ${need}` : hReq || "요청";
    INB.items.push({ id: inbSeq++, file: `${vendor || "업체"} 메일 본문 표(붙여넣기)${blocks.length > 1 ? ` ${added + 1}` : ""}`, vendor, code: vendor ? codeOf(vendor) : "", etd, rows, open: true,
      note: [jr < 0 && "입고수량 칸을 찾지 못해 비워 두었습니다. 업체가 보낸 수량을 아래 표에 적거나 「빈칸을 요청 수량대로」를 누르세요",
             odd.length && `숫자가 아닌 회신 ${odd.length}줄은 비워 두었습니다: ${odd.slice(0, 6).join(", ")}${odd.length > 6 ? " 외" : ""}`,
             fill.length && `공장 칸이 없어 이번 주 리스트로 채운 줄 ${fill.length}개`,
             rows.some((r) => !r.fac) && "공장을 모르는 줄이 있습니다(이번 주 리스트를 먼저 넣어 두면 채워집니다)"].filter(Boolean) });
    added++;
  }
  toast(`${vendor || "업체 미정"} 회신 표 ${added}개를 입고 목록에 넣었습니다. 아래에서 수량을 확인하고 받으세요.`);
  renderInbound();
}
function bindPaste() {
  if (!$("bpBox")) return;
  const vs = BP_BODY_VENDORS.filter((v) => CONFIG.vendors[v]), rest = CONFIG.order.filter((v) => !vs.includes(v));
  $("bpVendor").innerHTML = `<option value="">(업체 고르기 — 비우면 품목으로 짐작)</option><optgroup label="본문 표로 회신하는 업체">${vs.map((v) => `<option>${esc(v)}</option>`).join("")}</optgroup><optgroup label="다른 업체">${rest.map((v) => `<option>${esc(v)}</option>`).join("")}</optgroup>`;
  $("bpPaste").addEventListener("paste", (e) => {
    const d = e.clipboardData; if (!d) return;
    const html = d.getData("text/html"), text = d.getData("text/plain");
    setTimeout(() => { BP.tables = bpTables(html, text); BP.text = $("bpPaste").value; bpPreview(); }, 0);   // 글자는 칸에 그대로 들어가게 두고, 표 모양(HTML)은 따로 받아 둔다
  });
  $("bpPaste").addEventListener("input", () => { clearTimeout(BP.t); BP.t = setTimeout(bpPreview, 400); });
  $("bpCol").addEventListener("change", bpPreview);
  $("btnBpAdd").onclick = () => addBodyPaste().catch((e) => { console.error(e); toast("넣지 못했습니다: " + (e.message || e)); });
  $("btnBpClear").onclick = () => { $("bpPaste").value = ""; BP.tables = []; BP.text = ""; bpPreview(); };
}
