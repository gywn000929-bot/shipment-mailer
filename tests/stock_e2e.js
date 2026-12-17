// 재고 리스트 만들기(stock.html) 확인
// 실행: python -m http.server 8765 & → XLSX_LOCAL=/path/xlsx.bundle.js JSZIP_LOCAL=/path/jszip.min.js node tests/stock_e2e.js
// 실제 ERP 출고 파일로도 확인하려면 REAL_ERP=…xls(x) REAL_DAY=2026-12-19 REAL_FORM=에어_재고리스트.xlsx 를 더 준다(저장소에는 넣지 않음).
const { chromium } = require("playwright");
const fs = require("fs"), os = require("os"), path = require("path");
const BASE = process.env.BASE || "http://localhost:8765";
const XLSX = require(process.env.XLSX_LOCAL || "xlsx-js-style");
const ok = (c, m) => { if (!c) { console.error("FAIL:", m); process.exitCode = 1; } else console.log("ok:", m); };

function fixture(dir) {
  const H = ["No", "품목코드", "품목명△", "규격", "출고일자", "출고단위", "PALLET No", "ESTECH", "출고수량", "출고처명", "수주번호"];
  const d18 = new Date(2026, 11, 18), d19 = new Date(2026, 11, 19);
  const aoa = [H,
    [1, "S1", "\u00a0\u00a0SMH200-03H BLU", "HOUSING", d19, "PCS", "1", "N", 9000, "DAE-A ELECTRONICS (THAILAND) CO.,LTD", "F1DTP261001-001"],
    [2, "S1", "SMH200-03H BLU", "HOUSING", d19, "PCS", "1", "N", 3000, "DAE-A ELECTRONICS (THAILAND) CO.,LTD", "F2DTP261001-002"],
    [3, "S2", "25045TP", "TERMINAL", d19, "PCS", "2", "N", 55000, "DAE-A ELECTRONICS (THAILAND) CO.,LTD", "F2DTP261001-003"],
    [4, "S3", "1743221-1", "HOUSING", d18, "PCS", "6,7", "N", 27000, "DAE-A ELECTRONICS (THAILAND) CO.,LTD", "F5DTP261001-004"],
    [5, "S4", "YH396-03VR", "HOUSING", d19, "PCS", "2", "N", 12000, "태국대아", "F5DTP261001-005"]];
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), "Sheet1");
  const p = path.join(dir, "ket 대기 테스트.xlsx"); XLSX.writeFile(wb, p); return p;
}
async function route(page) {
  await page.route(/xlsx-js-style.*xlsx\.bundle\.js/, (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
  await page.route(/jszip.*\.js$/, (r) => r.fulfill({ path: process.env.JSZIP_LOCAL, contentType: "text/javascript" }));
  await page.route(/pretendard|fonts\.googleapis/, (r) => r.fulfill({ body: "", contentType: "text/css" }));
}
async function grab(page, click) {
  const [dl] = await Promise.all([page.waitForEvent("download"), click()]);
  const p = path.join(os.tmpdir(), "sk-" + Date.now() + ".xlsx"); await dl.saveAs(p);
  return { name: dl.suggestedFilename(), wb: XLSX.readFile(p, { cellStyles: true, bookFiles: true }), p };
}

(async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sk-"));
  const browser = await chromium.launch(), page = await browser.newPage({ acceptDownloads: true });
  const errs = []; page.on("pageerror", (e) => errs.push(e.message));
  await route(page);
  await page.goto(BASE + "/stock.html");
  await page.setInputFiles("#skFiles", fixture(dir));
  await page.waitForSelector('input[data-f="date"]');
  ok(await page.inputValue("#skDate") === "2026-12-19", "가장 늦은 출고일자를 기본으로");
  const sum = await page.textContent("#skSum");
  ok(/3품목/.test(sum) && /79,000/.test(sum), "12/19만: 3품목 합계 79,000 (" + sum + ")");
  await page.fill("#skPaste", "25045HP-07 BLU\t1000\nYH396-03VR\t500");
  ok(/4품목/.test(await page.textContent("#skSum")), "붙여넣기 품목 더함");
  await page.fill("#skTitle", "에어");
  const { name, wb } = await grab(page, () => page.click("#btnSkDl"));
  ok(name === "에어_재고리스트_1219.xlsx", "파일 이름 " + name);
  const ws = wb.Sheets["재고 리스트"], v = (a) => ws[a] && ws[a].v;
  ok(v("A1") === "에어" && v("B1") === "(26-12-19)", "제목 줄");
  ok(["품목명△", "출고수량", "팔레트", "수량", "팔레트", "수량", "팔레트", "수량"].every((h, i) => v(XLSX.utils.encode_cell({ r: 1, c: i })) === h), "머리글");
  const names = [3, 4, 5, 6].map((r) => v("A" + r)), qty = [3, 4, 5, 6].map((r) => v("B" + r));
  ok(JSON.stringify(names) === JSON.stringify(["25045HP-07 BLU", "25045TP", "SMH200-03H BLU", "YH396-03VR"]), "품목명 오름차순 " + names);
  ok(JSON.stringify(qty) === JSON.stringify([1000, 55000, 12000, 12500]), "수량 합산 " + qty);
  ok(v("A7") === "합 계" && ws.B7.f === "SUBTOTAL(9,B3:B6)", "합계 줄");
  const xml = wb.files ? "" : "";
  void xml;
  // 날짜 해제 → 12/18 추가
  await page.check('input[data-f="date"][value="2026-12-18"]');
  ok(/5품목/.test(await page.textContent("#skSum")), "12/18 켜면 품목 늘어남");
  // 실제 파일
  if (process.env.REAL_ERP) {
    await page.goto(BASE + "/stock.html"); await route(page);
    await page.setInputFiles("#skFiles", process.env.REAL_ERP);
    await page.waitForSelector('input[data-f="date"]');
    const day = process.env.REAL_DAY || "2026-12-19";
    await page.click('button[data-none="date"]'); await page.check(`input[data-f="date"][value="${day}"]`);
    const form = XLSX.readFile(process.env.REAL_FORM), fs1 = form.Sheets[form.SheetNames[0]];
    const want = XLSX.utils.sheet_to_json(fs1, { header: 1 }).slice(2).filter((r) => r[0] && r[0] !== "합 계");
    const got = await page.$$eval("#skTbl tr", (trs) => trs.slice(1).map((t) => [t.cells[0].textContent, +t.querySelector("input")?.value]).filter((r) => r[0] !== "합 계"));
    const g = new Map(got), miss = want.filter((r) => !g.has(r[0]));
    await page.fill("#skPaste", miss.map((r) => `${r[0]}\t${r[1]}`).join("\n"));
    const got2 = new Map(await page.$$eval("#skTbl tr", (trs) => trs.slice(1).map((t) => [t.cells[0].textContent, +t.querySelector("input")?.value])));
    const same = want.filter((r) => got2.get(r[0]) === r[1]).length;
    console.log(`실제: ERP ${day} ${got.length}품목, 양식 ${want.length}품목 중 ERP에 없는 ${miss.length}개 붙여넣기 → 수량 같음 ${same}/${want.length}`);
    const diff = want.filter((r) => got2.get(r[0]) !== r[1]).map((r) => `${r[0]} 양식 ${r[1]} / 화면 ${got2.get(r[0])}`);
    if (diff.length) console.log("다른 품목:", diff.join(" | "));
    const extra = [...got2.keys()].filter((k) => k !== "합 계" && !want.some((r) => r[0] === k)); if (extra.length) console.log("양식에 없는 품목:", extra.join(", "));
    await page.fill("#skTitle", "에어");
    const real = await grab(page, () => page.click("#btnSkDl"));
    fs.copyFileSync(real.p, path.join(process.env.OUT_DIR || os.tmpdir(), real.name));
    await page.screenshot({ path: path.join(process.env.OUT_DIR || os.tmpdir(), "stock_screen.png"), fullPage: true });
  }
  ok(!errs.length, "페이지 오류 없음 " + errs.join(" / "));
  await browser.close();
})();
