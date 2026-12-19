// ETD 바뀐 것 보기(etd.html) + 주별 기록(js/weekfile.js record) 확인.
// 실행: 저장소 루트에서  LC_ALL=C.UTF-8 node tests/etd_e2e.js
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const path = require("path"), fs = require("fs");
const ROOT = path.resolve(__dirname, "..");
const PORT = 8000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const PREV = fs.readFileSync(path.join(ROOT, "tests/fixtures/etd_prev.xlsx")), NOW = fs.readFileSync(path.join(ROOT, "tests/fixtures/etd_now.xlsx"));
const INDEX = [{ wk: "2026-12-21", name: "12월 4째주 선박 및 에어리스트의 건.xlsx", at: "2026-12-19T05:00:00Z", file: "history/2026-12-21.xlsx" },
  { wk: "2026-12-14", name: "12월 3째주 선박 및 에어리스트의 건.xlsx", at: "2026-12-19T05:00:00Z", file: "history/2026-12-14.xlsx" }];
const errs = [];
const must = (ok, msg) => { if (!ok) throw new Error(msg); console.log("  ✓ " + msg); };
async function ctxNew(browser) {
  const ctx = await browser.newContext({ locale: "ko-KR", timezoneId: "Asia/Seoul", acceptDownloads: true });
  await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
  if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
  await ctx.route("**/weeklist/current*", (r) => r.fulfill({ status: 404, body: "" }));
  await ctx.route("**/weeklist/history/index.json*", (r) => r.fulfill({ body: JSON.stringify(INDEX), contentType: "application/json" }));
  await ctx.route("**/weeklist/history/2026-12-14.xlsx*", (r) => r.fulfill({ body: PREV }));
  await ctx.route("**/weeklist/history/2026-12-21.xlsx*", (r) => r.fulfill({ body: NOW }));
  ctx.on("page", (p) => p.on("pageerror", (e) => errs.push(p.url().split("/").pop() + ": " + e.message)));
  return ctx;
}
(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  await new Promise((r) => setTimeout(r, 800));
  const browser = await chromium.launch(); let fail = 0;
  try {
    console.log("1) 기록 두 개를 골라 ETD별로 견줌");
    const ctx = await ctxNew(browser), p = await ctx.newPage();
    await p.goto(BASE + "etd.html");
    await p.waitForSelector("#itTbl tr:nth-child(2)");
    const sum = await p.$$eval("#etdSum tr", (t) => t.map((r) => [...r.cells].map((c) => c.textContent.trim())));
    const row = (l) => sum.find((r) => r[0].startsWith(l));
    must(row("12/18") && /지난 ETD/.test(row("12/18")[6]), "전 리스트의 12/18은 지난 ETD로 표시");
    must(row("1/1") && row("1/1")[1] === "310" && row("1/1")[3] === "50" && row("1/1")[5] === "-260", "1/1 ETD 전 310 → 후 50 (차이 -260)");
    must(row("1/8") && /새로 열린/.test(row("1/8")[6]), "1/8은 새로 열린 ETD");
    const it = await p.$$eval("#itTbl tr", (t) => t.slice(1).map((r) => [...r.cells].map((c) => c.textContent.trim())));
    const k = (cd) => (it.find((r) => r[2] === cd) || [])[0];
    must(k("M1") === "미뤄짐" && k("M2") === "당겨짐" && k("M3") === "줄어듦" && k("M4") === "없어짐" && k("M5") === "새로 생김", "미뤄짐·당겨짐·줄어듦·없어짐·새로 생김 구분");
    must(!k("M6") && !k("M7"), "지난 ETD만 있던 품목·그대로인 품목은 빼고 보여 줌");
    await p.click('#etdSum tr[data-e="2027-01-01"]');
    const one = await p.$$eval("#itTbl tr", (t) => t.slice(1).map((r) => r.cells[2].textContent.trim()));
    must(one.sort().join() === "M1,M2,M5", "1/1 ETD 줄을 누르면 그 ETD 품목만");
    const [dl] = await Promise.all([p.waitForEvent("download"), p.click("#btnXls")]);
    must(/^ETD 비교/.test(dl.suggestedFilename()), "엑셀로 받기");
    console.log("2) 파일을 골라 기록으로 올리기 (GitHub 흉내)");
    const puts = [];
    await ctx.route("https://api.github.com/**", async (r) => {
      const q = r.request();
      if (q.method() === "GET") return /index\.json/.test(q.url()) ? r.fulfill({ body: JSON.stringify({ sha: "s1", content: Buffer.from(JSON.stringify(INDEX)).toString("base64") }), contentType: "application/json" }) : r.fulfill({ status: 404, body: "{}" });
      puts.push({ url: q.url(), body: JSON.parse(q.postData()) }); return r.fulfill({ status: 201, body: "{}", contentType: "application/json" });
    });
    await p.evaluate(() => WeekFile.token("tok"));
    p.once("dialog", (d) => { must(/12\/14\(월\) 주/.test(d.message()), "확인 창에 주(첫 ETD 기준)가 나옴"); d.accept(); });
    const [fc] = await Promise.all([p.waitForEvent("filechooser"), p.click("#btnRec")]);
    await fc.setFiles({ name: "12월 3째주 고친 것.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: PREV });
    for (let i = 0; i < 100 && puts.length < 2; i++) await p.waitForTimeout(100);
    await p.waitForFunction(() => document.getElementById("btnRec").textContent.includes("기록으로 올리기") && !document.getElementById("btnRec").disabled);
    must(puts.length === 2 && /history\/2026-12-14\.xlsx$/.test(puts[0].url) && /history\/index\.json$/.test(puts[1].url), "엑셀과 기록 목록 두 파일을 올림");
    const idx = JSON.parse(Buffer.from(puts[1].body.content, "base64").toString("utf8"));
    must(idx.length === 2 && idx.find((x) => x.wk === "2026-12-14").name === "12월 3째주 고친 것.xlsx" && puts[1].body.sha === "s1", "같은 주 기록은 새 파일로 바뀌고 다른 주는 그대로");
    must(!puts.some((x) => /current/.test(x.url)), "이번 주 리스트(current)는 건드리지 않음");
    const k2 = await (await ctx.newPage()); await k2.goto(BASE + "etd.html?who=kim");
    must(!(await k2.isVisible("#btnRec")), "계장님 화면엔 올리기 버튼 없음");
    await ctx.close();
    must(!errs.length, "화면 오류 없음" + (errs.length ? ": " + errs.join(" / ") : ""));
  } catch (e) { fail = 1; console.error("✗ " + e.message); }
  await browser.close(); srv.kill();
  console.log(fail ? "실패" : "모두 통과"); process.exit(fail);
})();
