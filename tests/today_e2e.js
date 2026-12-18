// 오늘 메일 정리 화면 확인 (가짜 메일함). 먼저 가짜 메일함으로 메일 작성기 프로그램을 켠다:
//   python tests/make_inbox_fixture.py fx.json $(date +%F)
//   INBOX_FAKE=fx.json INBOX_SAVE_ROOT=/tmp/root python web_app.py --no-browser
//   node tests/today_e2e.js [http://127.0.0.1:8765] [스크린샷 폴더]
const { chromium } = require("playwright");
const BASE = process.argv[2] || "http://127.0.0.1:8765";
const SHOT = process.argv[3] || ".";
(async () => {
  const browser = await chromium.launch();
  const ctx = await browser.newContext({ viewport: { width: 1400, height: 1000 } });
  await ctx.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" }));   // 저장소에 실제로 올린 이번 주 리스트는 이 점검에 쓰지 않음
  if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));   // CDN이 막힌 곳에서 확인할 때
  await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
  const page = await ctx.newPage();
  const errs = []; page.on("pageerror", (e) => errs.push(e.message));
  await page.goto(BASE + "/today.html");
  await page.waitForFunction(() => /정리한 적이 없습니다|정리 ·/.test(document.getElementById("tdStatus").textContent));
  await page.click("#btnRun");
  await page.waitForFunction(() => /정리 끝/.test(document.getElementById("tdStatus").textContent), null, { timeout: 30000 });
  const status = await page.textContent("#tdStatus");
  console.log("status:", status);
  const todo = await page.textContent("#tdTodo");
  for (const w of ["KET 출하내역", "인보이스", "태국 NEW PO", "거래명세서", "필룩스", "답이 안 온 요청 2건"]) if (!todo.includes(w)) throw new Error("오늘 할 일에 없음: " + w);
  const fu = await page.$$eval("[data-fu]", (x) => x.length); if (fu !== 2) throw new Error("답 안 온 요청 수 " + fu);
  await page.screenshot({ path: SHOT + "/today.png", fullPage: true });
  // 재요청 초안
  await page.check("#tdFuAll"); await page.click("#btnFu");
  await page.waitForFunction(() => /재요청 초안 2통/.test(document.getElementById("toast").textContent));
  // KET 출하내역 → ket-check 에 넣기
  const [k] = await Promise.all([ctx.waitForEvent("page"), page.click("#tdTodo a:has-text('KET 출하↔입고 대조에 넣기')")]);
  k.on("pageerror", (e) => errs.push("ket-check: " + e.message));
  await k.waitForFunction(() => /넣었습니다/.test((document.getElementById("ibMsg") || {}).textContent || ""), null, { timeout: 15000 });
  const shipName = await k.textContent("#cmpShipName");
  console.log("ket-check 출하내역 칸:", shipName, "|", (await k.textContent("#ibMsg")));
  if (!/대아홀딩스 주식회사_\d{8}\.xlsx/.test(shipName)) throw new Error("ket-check 파일 칸 비어 있음");
  await k.waitForFunction(() => { const x = RPA.rpaIn; const rows = x ? (Array.isArray(x) ? x : [x]).flatMap((t) => t.rows || t.lines || []) : []; return rows.length >= 2; }, null, { timeout: 10000 })
    .catch(async () => { throw new Error("ket-check가 출하내역을 읽지 못함: " + (await k.textContent("#cmpSum"))); });
  console.log("ket-check 요약:", (await k.textContent("#cmpSum")).slice(0, 120));
  await k.screenshot({ path: SHOT + "/ket-check.png" });
  // 인보이스: 화면 안 버튼으로 고르기
  const iv = await ctx.newPage(); iv.on("pageerror", (e) => errs.push("invoice: " + e.message));
  await iv.goto(BASE + "/invoice.html");
  await iv.click("#ibBtn");
  await iv.waitForSelector("button[data-ib]");
  await iv.click("button[data-ib]");
  await iv.waitForFunction(() => /넣었습니다/.test(document.getElementById("ibMsg").textContent));
  const invName = await iv.textContent("#invName");
  console.log("invoice 칸:", invName);
  if (!/F2DAE261127DT-EX\(D\)\.xlsx/.test(invName)) throw new Error("invoice 파일 칸 비어 있음");
  console.log("invoice 칸 선택:", (await iv.textContent("#invPick")).slice(0, 100));
  await iv.screenshot({ path: SHOT + "/invoice.png" });
  if (errs.length) throw new Error("페이지 오류: " + errs.join(" / "));
  console.log("OK");
  await browser.close();
})().catch((e) => { console.error(e); process.exit(1); });
