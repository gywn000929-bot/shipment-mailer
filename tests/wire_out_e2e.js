// 전선 연동단가 5번 칸: LS 출고단가(USD) 확인
// 실행: python -m http.server 8765 & → XLSX_LOCAL=/path/xlsx.bundle.js node tests/wire_out_e2e.js
// 업체 단가는 공개 저장소에 넣지 않으므로 같은 양식의 합성 표로 확인한다.
const { chromium } = require("playwright");
const fs = require("fs"), os = require("os"), path = require("path");
const BASE = process.env.BASE || "http://localhost:8765";
const XLSX = require(process.env.XLSX_LOCAL || "xlsx-js-style");

(async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "wo-"));
  const w = (aoa, name) => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), "Sheet1"); const p = path.join(dir, name); XLSX.writeFile(wb, p); return p; };
  const table = w([["단 가 표"], [], ["품 명", "규 격", "단가", "단 위", "동량", "동영향", "주석량", "주석영향", "기준단가", null, "당월단가", null, "비고"],
    [null, null, "적용", null, "(g/m)", "(\\/m)", "(g/m)", "(\\/m)"],
    [null, null, "구분", null, null, null, null, 18770, 7000, "원/KG", 18384, "원/KG"],
    ["DIWF-LF", "1X0.5SQ(20/0.180A)", "연동(M-1)", "M", 4.63, null, 0, null, 129.7],
    ["UL1015(FX)-LF", "1X20AWG(26/0.160TA)", "연동(M-1)", "M", 4.86, null, 0.15, null, 83.9],
    ["UL1015(FX)-LF", "1X20AWG(26/0.160TA)", "연동(M-1)", "M", 4.86, null, 0.15, null, 73, null, null, null, "LS VN"]], "2026년 12월 내수동가 테스트_대아홀딩스.xlsx");
  const out = w([["No", "품목코드", "품목명", "규격", "출고일자", "출고단위", "출고수량", "출고단가", "화폐단위", "출고처명"],
    [1, "S1", "DIWF 0.5SQ BLU", "WIRE", "2026-12-03", "M", 100, 0.14429, "USD", "태국대아"],
    [2, "S2", "UL1015 #20 RED", "WIRE", "2026-12-03", "M", 100, 0.10371, "USD", "태국대아"],
    [3, "S2", "UL1015 #20 RED", "WIRE", "2026-12-04", "M", 100, 0.11233, "USD", "태국대아"],
    [4, "S3", "UL1015 #20 BLU", "WIRE", "2026-12-04", "M", 100, 0.2, "USD", "태국대아"],
    [5, "G1", "FTIX-FDG3", "WIRE ASSEMBLY", "2026-12-04", "PCS", 100, 16.37, "USD", "FIRSTTECH"]], "출고내역 테스트.xlsx");
  const inb = w([["No ", "품목코드", "품목명", "규격", "입고일자", "입고수량", "단가", "거래처명"],
    [1, "S1", "DIWF 0.5SQ BLU", "WIRE", "2026-11-02", 100, 190.8, "비아이티 이앤엠 주식회사"],
    [2, "X1", "UL3398 #24 GRY", "WIRE", "2026-11-02", 100, 82.6, "주식회사 경신전선"]], "bit 입고 테스트.xlsx");

  const browser = await chromium.launch();
  const ctx = await browser.newContext({ acceptDownloads: true });
  await ctx.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" }));
  if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
  await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
  const page = await ctx.newPage();
  const errs = []; page.on("pageerror", (e) => errs.push(e.message));
  const must = (c, m) => { if (!c) throw new Error(m); };
  await page.goto(BASE + "/wire-price.html");
  await page.fill("#wpMonth", "2026-12"); await page.dispatchEvent("#wpMonth", "change");
  await page.setInputFiles("#wpFiles", table);
  await page.waitForFunction(() => document.querySelectorAll("#wpBody tr").length >= 3);
  must(await page.inputValue("#wpCu") === "18384", "단가표의 내수동가로 채움");
  await page.fill("#woFx", "1340"); await page.dispatchEvent("#woFx", "input");
  await page.setInputFiles("#woFiles", out);
  await page.waitForFunction(() => document.querySelectorAll("#woOut tbody tr").length >= 3);
  const rows = await page.$$eval("#woOut tbody tr", (t) => t.map((r) => [...r.children].map((c) => c.innerText.trim())));
  must(rows.length === 3, "LS 전선 3품목만 (완제품 제외): " + rows.length);
  const by = (code) => rows.find((r) => r[0] === code);
  must(by("S1")[5] === "0.14429", "DIWF 출고단가 " + by("S1")[5]);
  must(by("S2")[5] === "0.10371" && /0\.11233/.test(by("S2")[6]), "UL1015 #20 VN·일반 " + by("S2").join("|"));
  must(/일반 줄 값/.test(by("S2")[7]), "전산 값이 일반 줄 값이면 알려 줌");
  must(/다름/.test(by("S3")[7]), "다른 값 표시");
  must(/다른 값 1개/.test(await page.textContent("#woOut .box")), "요약에 다른 값 개수");
  // 입고 파일: 비아이티 줄만
  await page.click("#woClear");
  await page.setInputFiles("#woFiles", inb);
  await page.waitForFunction(() => document.querySelectorAll("#woOut tbody tr").length === 1);
  const [d] = await Promise.all([page.waitForEvent("download"), page.click("#woXlsx")]);
  must(d.suggestedFilename() === "LS 출고단가_202612.xlsx", "파일 이름 " + d.suggestedFilename());
  // 환율은 달마다 기억
  await page.reload(); await page.fill("#wpMonth", "2026-12"); await page.dispatchEvent("#wpMonth", "change");
  must(await page.inputValue("#woFx") === "1340", "환율 기억");
  await page.fill("#wpMonth", "2027-01"); await page.dispatchEvent("#wpMonth", "change");
  must(/지난달 값/.test(await page.textContent("#woFxNote")), "다음 달엔 지난달 환율 안내");
  must(!errs.length, "페이지 오류: " + errs.join(" / "));
  await browser.close();
  console.log("OK wire-out");
})().catch((e) => { console.error("FAIL", e.message); process.exit(1); });
