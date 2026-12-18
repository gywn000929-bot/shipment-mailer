// 전선 연동단가 계산(wire-price.html) 확인
// 실행: python -m http.server 8765 & → XLSX_LOCAL=/path/xlsx.bundle.js node tests/wire_price_e2e.js
// 실제 메일 첨부로도 확인하려면 REAL_LS=…xlsx REAL_MB=…xlsx 를 더 준다(저장소에는 넣지 않음).
const { chromium } = require("playwright");
const fs = require("fs"), os = require("os"), path = require("path");
const BASE = process.env.BASE || "http://localhost:8765";
const XLSX = require(process.env.XLSX_LOCAL || "xlsx-js-style");

function fixtures(dir) {
  // LS·BIT 양식과 같은 머리글 구조의 가짜 단가표
  const ls = [["단 가 표"], [], ["품 명", "규 격", "단가", "단 위", "동량", "동영향", "주석량", "주석영향", "기준단가", null, "당월단가", null, "비고"],
    [null, null, "적용", null, "(g/m)", "(\\/m)", "(g/m)", "(\\/m)"],
    [null, null, "구분", null, null, null, null, 18770, 7000, "원/KG", 18384, "원/KG"],
    ["TEST-A", "1X0.5SQ", "연동(M-1)", "M", 4.63, null, 0, null, 129.7],
    ["TEST-B", "1X22AWG", "연동(M-1)", "M", 3.18, null, 0.1, null, 53.5, null, null, null, "LS VN"],
    ["UL1015(FX)-LF", "1X22AWG(17/0.160TA)", "연동(M-1)", "M", 3.18, null, 0.1, null, 63.2],
    ["UL1015(FX)-LF", "1X22AWG(17/0.160TA)", "연동(M-1)", "M", 3.18, null, 0.1, null, 53.5, null, null, null, "LS VN"]];
  // 명보 양식: 100원 구간
  const head = ["NO.", "제품명 및 규격", "Unit", "구간"], row = [1, "TEST-C #22X2C", "M", 1.2];
  for (let i = 0; i <= 45; i++) { const lo = 15700 + i * 100; head.push(lo.toLocaleString("en-US") + "\n~" + (lo + 99).toLocaleString("en-US")); row.push(307.4 + 1.272 * i); }
  const mb = [["대아홀딩스 _ 연동단가표(전월 LME 고시가 기준)"], [], head, [], row];
  const w = (aoa, name, sheet) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), sheet); const p = path.join(dir, name); XLSX.writeFile(wb, p); return p; };
  // 전산 입고현황 양식 (머리글 일부)
  const H = ["No ", "입고번호", "순번", "품목명△", "규격", "입고일자", "입고수량", "단위중량", "단가", "거래처명", "발주번호"];
  const erp = [H,
    [1, "MI-1", 1, "UL1015 #22 RED", "WIRE", "2026-12-02", 1000, 0.01, 0, "비아이티 이앤엠 주식회사", "PO-1"],
    [2, "MI-1", 2, "UL1015 #22 BLU", "WIRE", "2026-12-02", 500, 0.01, 101.3, "비아이티 이앤엠 주식회사", "PO-1"],
    [3, "MI-2", 1, "UL3398 #24 GRY", "WIRE", "2026-11-20", 300, 0.004, 82.6, "주식회사 경신전선", "PO-2"],
    [4, "MI-3", 1, "UL3398 #24 GRY", "WIRE", "2026-11-27", 300, 0.004, 0, "주식회사 경신전선", "PO-3"],
    [5, "MI-4", 1, "UL3398 #26 BLK", "WIRE", "2026-12-02", 300, 0.003, 0, "주식회사 경신전선", "PO-4"],
    [6, "MI-5", 1, "UL1015 #18 RED", "WIRE", "2026-12-02", 100, 0.01, 0, "비아이티 이앤엠 주식회사", "PO-5"],
    [7, "MI-6", 1, "XYZ", "ETC", "2026-12-02", 100, 0, 0, "다른업체", "PO-6"],
    [null, null, null, "계"]];
  return [w(ls, "BIT 단가표 테스트.xlsx", "대아홀딩스(주)"), w(mb, "명보연동단가표 테스트.xlsx", "단가표"), w(erp, "전산 입고 테스트.xlsx", "Sheet1")];
}

(async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "wp-"));
  const [f1, f2, erpFile] = fixtures(dir), files = [f1, f2];
  const browser = await chromium.launch();
  const ctx = await browser.newContext({ acceptDownloads: true });
  await ctx.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" }));   // 저장소에 실제로 올린 이번 주 리스트는 이 점검에 쓰지 않음
  if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
  await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
  const page = await ctx.newPage();
  const errs = []; page.on("pageerror", (e) => errs.push(e.message));
  await page.goto(BASE + "/wire-price.html");
  await page.setInputFiles("#wpFiles", files);
  await page.waitForFunction(() => document.querySelectorAll("#wpBody tr").length >= 3);
  // LME로 계산: 12월 동가표지 값 → 18,384
  await page.fill("#wpMonth", "2026-12");
  await page.dispatchEvent("#wpMonth", "change");
  await page.click("summary");
  await page.fill("#wpLme", "13165.88"); await page.fill("#wpTts", "1353.69");
  await page.click("#wpLmeBtn");
  const cu = await page.inputValue("#wpCu");
  if (cu !== "18384") throw new Error("LME 계산 동가 " + cu);
  const cells = await page.$$eval("#wpBody tr", (trs) => trs.map((tr) => [...tr.children].map((td) => td.textContent.trim())));
  const get = (name) => { const r = cells.find((c) => c[2] === name); if (!r) throw new Error(name + " 줄 없음 " + JSON.stringify(cells)); return r[7]; };
  const want = { "TEST-A": "182.4", "TEST-B": "91.6", "TEST-C #22X2C": "340" };
  for (const k in want) if (get(k) !== want[k]) throw new Error(k + " 단가 " + get(k) + " (기대 " + want[k] + ")");
  // 명세서 339 → 다름 + 구간 안내
  const idx = cells.findIndex((c) => c[2] === "TEST-C #22X2C");
  await page.fill(`#wpBody tr:nth-child(${idx + 1}) input.wpStmt`, "339");
  await page.waitForTimeout(800);
  const mark = await page.textContent(`#wpBody tr:nth-child(${idx + 1}) td:nth-child(11)`);
  if (!/18,200~18,299/.test(mark)) throw new Error("구간 안내 없음: " + mark);
  // 전월 비교: 11월 동가를 넣으면 12월에 전월 단가가 나온다
  await page.fill("#wpMonth", "2026-11"); await page.dispatchEvent("#wpMonth", "change");
  await page.fill("#wpCu", "19000"); await page.dispatchEvent("#wpCu", "input");
  await page.fill("#wpMonth", "2026-12"); await page.dispatchEvent("#wpMonth", "change");
  const prev = await page.$$eval("#wpBody tr", (trs) => trs.map((tr) => tr.children[6].textContent.trim()));
  if (!prev.every((v) => v)) throw new Error("전월 단가 빈칸: " + prev);
  const [dl] = await Promise.all([page.waitForEvent("download"), page.click("#wpXlsx")]);
  if (!/전선 연동단가_202612_동가18384\.xlsx/.test(dl.suggestedFilename())) throw new Error("파일명 " + dl.suggestedFilename());
  // 4번: 전산 입고 파일 → 0원 줄 단가
  await page.setInputFiles("#weFiles", erpFile);
  await page.waitForSelector("#weOut table");
  const er = await page.$$eval("#weOut h3 + .row + .wpTbl tr", (trs) => trs.slice(1).map((tr) => [...tr.children].map((td) => td.textContent.trim())));
  const byNo = (no, nm) => { const r = er.find((c) => c[0] === no && c[5] === nm); if (!r) throw new Error("4번 줄 없음 " + no + " " + JSON.stringify(er)); return r; };
  if (byNo("MI-1", "UL1015 #22 RED")[8] !== "91.6") throw new Error("VN 줄 단가 " + JSON.stringify(byNo("MI-1", "UL1015 #22 RED")));
  if (!/다름|≠/.test(byNo("MI-1", "UL1015 #22 BLU")[10])) throw new Error("다른 단가 표시 없음");
  const ks = byNo("MI-3", "UL3398 #24 GRY");
  if (ks[3] !== "2026-12" || ks[8] !== "82.6" || !/참고/.test(ks[10])) throw new Error("경신 참고값 " + JSON.stringify(ks));
  if (!/이전 단가 없음/.test(byNo("MI-4", "UL3398 #26 BLK")[10])) throw new Error("경신 이력 없음 표시");
  if (!/연결 안 됨/.test(byNo("MI-5", "UL1015 #18 RED")[10])) throw new Error("미연결 표시");
  if (er.some((c) => c[5] === "XYZ")) throw new Error("다른 업체 줄이 들어감");
  // 연결을 일반 줄로 바꾸면 101.3
  const sel = await page.$('#weOut select.weMap[data-g="BIT E&M(LS)|UL1015 AWG22"]');
  const normal = await sel.$$eval("option", (os) => os.find((o) => /UL1015/.test(o.textContent) && !/VN/.test(o.textContent)).value);
  await sel.selectOption(normal);
  await page.waitForFunction(() => [...document.querySelectorAll("#weOut tr")].some((tr) => tr.children[5] && tr.children[5].textContent === "UL1015 #22 RED" && tr.children[8].textContent === "101.3"));
  const [dl2] = await Promise.all([page.waitForEvent("download"), page.click("#weXlsx")]);
  if (!/전선 입고단가_202612\.xlsx/.test(dl2.suggestedFilename())) throw new Error("4번 파일명 " + dl2.suggestedFilename());
  // 실제 첨부 파일(선택)
  if (process.env.REAL_LS && process.env.REAL_MB) {
    await page.click("#wpReset").catch(() => {});
    page.on("dialog", (d) => d.accept());
    await page.click("#wpReset");
    await page.setInputFiles("#wpFiles", [process.env.REAL_LS, process.env.REAL_MB]);
    await page.waitForFunction(() => document.querySelectorAll("#wpBody tr").length >= 15);
    const real = await page.$$eval("#wpBody tr", (trs) => trs.map((tr) => [...tr.children].map((td) => td.textContent.trim())));
    console.log(real.map((r) => [r[1], r[2], r[3], r[4], r[7]].join(" | ")).join("\n"));
    if (process.env.REAL_ERP) {
      await page.click("#weClear");
      await page.setInputFiles("#weFiles", process.env.REAL_ERP.split(","));
      await page.waitForFunction((n) => (document.querySelector("#weOut .box") || {}).textContent && document.querySelector("#weOut .box").textContent.split(",").length >= n, process.env.REAL_ERP.split(",").length);
      console.log(await page.textContent("#weOut .box"));
      const links = await page.$$eval("#weOut select.weMap", (ss) => ss.map((s) => s.getAttribute("data-g") + " → " + (s.selectedOptions[0] || {}).textContent));
      console.log(links.join("\n"));
      const rr = await page.$$eval("#weOut h3 + .row + .wpTbl tr", (trs) => trs.slice(1, 400).map((tr) => [...tr.children].map((td) => td.textContent.trim())));
      const seen = {}; rr.forEach((r) => { const k = r[4] + " " + r[5]; if (!seen[k]) { seen[k] = 1; console.log([r[2], r[3], r[4], r[5], r[8], r[10]].join(" | ")); } });
    }
  }
  if (errs.length) throw new Error("페이지 오류: " + errs.join("; "));
  console.log("OK wire-price");
  await browser.close();
})().catch((e) => { console.error("FAIL", e.message); process.exit(1); });
