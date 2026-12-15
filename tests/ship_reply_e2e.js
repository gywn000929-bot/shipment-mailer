// 선적 가능일 회신 화면 확인 (가짜 메일함 + 시험 엑셀). 먼저 가짜 메일함으로 메일 작성기 프로그램을 켠다:
//   python tests/make_inbox_fixture.py fx.json 2026-12-15
//   INBOX_FAKE=fx.json INBOX_SAVE_ROOT=/tmp/root python web_app.py --no-browser
//   node tests/ship_reply_e2e.js [http://127.0.0.1:8765] [시험 엑셀 폴더] [스크린샷 폴더]
//   시험 엑셀 폴더: 주간리스트.xlsx, "REQUEST AIR ETD 18-DEC-26.xlsx" (tests 안의 설명 참고)
const { chromium } = require("playwright");
const BASE = process.argv[2] || "http://127.0.0.1:8765";
const DIR = process.argv[3] || ".";
const SHOT = process.argv[4] || ".";
const must = (cond, msg) => { if (!cond) throw new Error(msg); };
(async () => {
  const browser = await chromium.launch();
  const ctx = await browser.newContext({ viewport: { width: 1400, height: 1000 }, acceptDownloads: true });
  if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
  await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
  await ctx.addInitScript(() => { window.SR_NOW = "2026-12-15T09:00:00"; try { if (!sessionStorage.srInit) { localStorage.clear(); sessionStorage.srInit = 1; } } catch (e) {} });   // 화요일 기준
  const page = await ctx.newPage();
  const errs = []; page.on("pageerror", (e) => errs.push(e.message));

  // 1) 오늘 메일 정리 → 태국 PO 링크
  await page.goto(BASE + "/today.html");
  await page.waitForFunction(() => /정리한 적이 없습니다|정리 ·/.test(document.getElementById("tdStatus").textContent));
  await page.click("#btnRun");
  await page.waitForFunction(() => /정리 끝/.test(document.getElementById("tdStatus").textContent), null, { timeout: 30000 });
  const todo = await page.textContent("#tdTodo");
  must(todo.includes("선적 가능일 회신 2건"), "오늘 할 일에 선적 가능일 회신 없음: " + todo);
  const [sr] = await Promise.all([ctx.waitForEvent("page"), page.click("#tdTodo a:has-text('선적 가능일 회신'):near(:text('NEW PO HOLDINGS'))")]);
  sr.on("pageerror", (e) => errs.push("ship-reply: " + e.message));
  await sr.waitForFunction(() => document.querySelectorAll("#srGrid tr").length > 1, null, { timeout: 20000 });
  must(/NEW PO HOLDINGS/.test(await sr.textContent("#srMailNow")), "회신할 메일이 안 잡힘");
  must((await sr.inputValue("#srSubject")) === "RE: NEW PO HOLDINGS>>F1DTP261214-007", "제목");

  // 2) 주간 리스트 넣기 → 재고·선박 ETD로 계산
  await sr.setInputFiles("#srList", `${DIR}/주간리스트.xlsx`);
  await sr.waitForFunction(() => /19-Dec/.test(document.getElementById("srVesselNow").textContent));
  let text = await sr.inputValue("#srText");
  console.log("---- PO 회신\n" + text);
  must(text.startsWith("Received. Thanks."), "첫 줄");
  must(/By air ETD 18-Dec\n- F1DTP261214-007-1 M010-000101 PHR-8 : 2,000/.test(text), "PHR-8 에어 18-Dec (재고 있음, 납기 12/20 → 선박이면 늦음)");
  must(/By vessel ETD 19-Dec\n- F1DTP261214-007-2 M020-000202 MG610455T : 1,000/.test(text), "MG610455T 재고분 선박 19-Dec");
  must(/By vessel ETD 26-Dec\n- F1DTP261214-007-2 M020-000202 MG610455T : 4,000/.test(text), "나머지 4,000 준비 7일 뒤 선박 26-Dec");
  await sr.screenshot({ path: SHOT + "/ship-reply.png", fullPage: true });

  // 3) 방법 바꾸기: 둘째 줄을 에어로 → 18-Dec + 12/22 준비분은 12/25(금, 수요일 마감 12/23)
  await sr.selectOption('select[data-i="1"]', "air");
  text = await sr.inputValue("#srText");
  must(/By air ETD 18-Dec\n- F1DTP261214-007-1 M010-000101 PHR-8 : 2,000\n- F1DTP261214-007-2 M020-000202 MG610455T : 1,000/.test(text), "에어로 바꾼 재고분");
  must(/By air ETD 25-Dec\n- F1DTP261214-007-2 M020-000202 MG610455T : 4,000/.test(text), "에어 나머지 25-Dec: " + text);
  // 한 줄만 남기면 한 문장
  await sr.uncheck('input[data-i="1"][data-k="use"]');
  text = await sr.inputValue("#srText");
  must(text === "Received. Thanks.\nIt can be shipped by air ETD 18-Dec.", "한 줄 회신: " + JSON.stringify(text));

  // 4) Outlook 초안 (가짜 메일함은 요청마다 새로 만들어져 아침 초안이 없으므로 "새 회신 초안". 채우기는 tests/test_inbox_router.py에서 확인)
  sr.on("dialog", (d) => { errs.push("알림창: " + d.message()); d.dismiss(); });
  await sr.click("#btnSrOutlook");
  await sr.waitForFunction(() => /회신 초안을 만들었습니다|초안에 선적 가능일을 넣었습니다/.test(document.getElementById("toast").textContent), null, { timeout: 15000 });

  // 5) .eml · 엑셀 받기
  const [eml] = await Promise.all([sr.waitForEvent("download"), sr.click("#btnSrEml")]);
  const p = await eml.path(), raw = require("fs").readFileSync(p, "latin1");
  must(/X-Unsent: 1/.test(raw) && eml.suggestedFilename().endsWith(".eml"), "eml");
  const body = Buffer.from(raw.split("\r\n\r\n")[1].replace(/\r\n/g, ""), "base64").toString("utf8");
  must(body.includes("It can be shipped by air ETD 18-Dec."), "eml 본문");
  const [xl] = await Promise.all([sr.waitForEvent("download"), sr.click("#btnSrXlsx")]);
  must(/^선적가능일_20261215\.xlsx$/.test(xl.suggestedFilename()), "엑셀 이름 " + xl.suggestedFilename());

  // 6) REQUEST AIR 파일 (600>>1,200 → 1,200, 500>>0 은 뺌, URGENT)
  await sr.click("#btnSrClear");
  await sr.setInputFiles("#srFiles", `${DIR}/REQUEST AIR ETD 18-DEC-26.xlsx`);
  await sr.waitForFunction(() => document.querySelectorAll("#srGrid tr").length === 3);
  text = await sr.inputValue("#srText");
  console.log("---- REQUEST AIR 회신\n" + text);
  must(/By air ETD 18-Dec\n- M010-000101 PHR-8 : 500/.test(text), "PHR-8 에어 18-Dec");
  must(/By air ETD 8-Jan\n- M030-000303 7116-4101 : 1,200/.test(text), "YAZAKI 추가 발주 21일(1/5 화 준비) → 금요일 8-Jan");
  must(!/ZERO/.test(text), "500>>0 줄은 빠져야 함");
  const bad = await sr.$$eval("#srGrid tr.bad", (x) => x.map((t) => t.textContent));
  must(bad.length === 1 && /7116-4101/.test(bad[0]), "URGENT인데 늦는 줄만 빨강: " + bad.join(" | "));
  // 붙여넣기
  await sr.click("#btnSrClear");
  await sr.evaluate(() => { const dt = new DataTransfer(); dt.setData("text/plain", "Item cd\tPart Name\tMaker\tQty\tNEED ETD\nM010-000101\tPHR-8\tJST\t300\t30-Dec-26"); document.getElementById("srPaste").dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true })); });
  text = await sr.inputValue("#srText");
  must(text.includes("It can be shipped by vessel ETD 19-Dec."), "붙여넣기 요청 자동(NEED ETD 30-Dec, 선박 19-Dec로 충분)… " + text);

  await sr.screenshot({ path: SHOT + "/ship-reply-request.png", fullPage: true });
  if (errs.length) throw new Error("페이지 오류: " + errs.join(" / "));
  console.log("OK");
  await browser.close();
})().catch((e) => { console.error("FAIL", e.message); process.exit(1); });
