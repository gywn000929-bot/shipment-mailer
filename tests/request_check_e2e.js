// 태국 Request·Forecast 검증 화면 확인. 실제 파일(회사 자료라 저장소에 넣지 않음)이 있는 폴더를 준다:
//   python -m http.server 8000 &
//   node tests/request_check_e2e.js <파일 폴더> [http://127.0.0.1:8000] [스크린샷 폴더]
// 폴더 안: Request SEA …(F1).xlsx, …(F2).xlsx, FORECAST … F1.xlsx, … F2.xlsx  (2026-12-04 메일 첨부 + 12/01 FORECAST)
// 기대 건수는 2026-12-10 손으로 만든 "태국_FC_Request_검증.xlsx"와 같다.
const { chromium } = require("playwright");
const fs = require("fs"), path = require("path");
const DIR = process.argv[2], BASE = process.argv[3] || "http://127.0.0.1:8000", SHOT = process.argv[4] || ".";
const EXPECT = { miss: 92, under: 112, over: 10, noFc: 22, dups: 15, pack: 2 };
(async () => {
  const files = fs.readdirSync(DIR).filter((f) => /\.xlsx$/i.test(f)).map((f) => path.join(DIR, f));
  const browser = await chromium.launch();
  const ctx = await browser.newContext({ viewport: { width: 1400, height: 1000 }, acceptDownloads: true });
  if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
  await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
  const page = await ctx.newPage();
  const errs = []; page.on("pageerror", (e) => errs.push(e.message));
  await page.goto(BASE + "/request-check.html");
  await page.fill("#rcBase", "2026-12-10");
  await page.setInputFiles("#rcFiles", files);
  await page.waitForFunction(() => RC.res && RC.res.facs.length === 2, null, { timeout: 30000 });
  const got = await page.evaluate(() => Object.fromEntries(["miss", "under", "over", "noFc", "dups", "pack", "stockDiff"].map((k) => [k, RC.res[k].length])));
  const pct = await page.evaluate(() => RC.res.per.map((p) => `${p.fac} 순부족 ${Math.round(p.shortSum)} 요청 ${p.nearSum} REF ${p.refErr}`));
  console.log("건수:", JSON.stringify(got)); console.log(pct.join(" | "));
  const bad = Object.entries(EXPECT).filter(([k, v]) => got[k] !== v);
  await page.screenshot({ path: SHOT + "/request-check.png", fullPage: false });
  for (const k of ["under", "noFc"]) { await page.click(`[data-rctab=${k}]`); }
  await page.screenshot({ path: SHOT + "/request-check-tab.png" });
  const [dl] = await Promise.all([page.waitForEvent("download"), page.click("#btnRcXlsx")]);
  const xp = path.join(SHOT, dl.suggestedFilename()); await dl.saveAs(xp); console.log("엑셀:", dl.suggestedFilename());
  await page.fill("#rcTo", "test@example.com");
  const [de] = await Promise.all([page.waitForEvent("download"), page.click("#btnRcEml")]);
  const ep = path.join(SHOT, de.suggestedFilename()); await de.saveAs(ep);
  const eml = fs.readFileSync(ep, "utf8");
  if (!/^X-Unsent: 1/.test(eml) || !/To: test@example.com/.test(eml) || !/filename\*=UTF-8''/.test(eml)) throw new Error("eml 모양이 이상함");
  console.log("메일:", de.suggestedFilename());
  await browser.close();
  if (errs.length) throw new Error("화면 오류: " + errs.join(" / "));
  if (bad.length) throw new Error("건수 다름: " + bad.map(([k, v]) => `${k} 기대 ${v} 실제 ${got[k]}`).join(", "));
  console.log("OK");
})().catch((e) => { console.error(e.message || e); process.exit(1); });
