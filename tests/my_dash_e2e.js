// 내 대시보드(gj/dash.html, 남효주 전용 첫 화면) 확인.
// 실행: 저장소 루트에서  LC_ALL=C.UTF-8 node tests/my_dash_e2e.js [스크린샷 폴더]
// 확인하는 것
//  1) 월요일·수요일·토요일에 그 요일 카드·오늘 할 일이 맞게 나온다
//  2) 오늘 할 일 체크가 📅 이번 주 할 일(my.html)과 같이 저장된다 (양쪽 방향)
//  3) 이번 주 리스트를 넣으면 「내 업체 출하 요청 메일」 카드로 연 메일 작성기에 리스트가 자동으로 들어가고, 남효주 설정 파일로 열린다
//  4) 이번 주 진행 표에 카드마다 줄 + 이번 주 할 일 체크 줄
//  5) 계장님 홈(gj/index.html?who=kim)에는 대시보드 링크가 없고 안내가 그대로, 남효주 PC 홈에는 링크가 있다
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const path = require("path");
const ROOT = path.resolve(__dirname, "..");
const PORT = 8000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const SHOT = process.argv[2] || "";
const LIST = path.join(ROOT, "sample/ship_sample.xlsx");
const MON = new Date("2026-12-14T10:00:00+09:00"), WED = new Date("2026-12-16T10:00:00+09:00"), SAT = new Date("2026-12-19T10:00:00+09:00");
const errs = [];
const must = (ok, msg) => { if (!ok) throw new Error(msg); console.log("  ✓ " + msg); };

async function ctxAt(browser, when) {
  const ctx = await browser.newContext({ viewport: { width: 1400, height: 1000 }, locale: "ko-KR", timezoneId: "Asia/Seoul" });
  await ctx.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" }));   // 저장소에 실제로 올린 이번 주 리스트는 이 점검에 쓰지 않음
  await ctx.clock.install({ time: when });
  await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
  if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
  ctx.on("page", (p) => p.on("pageerror", (e) => errs.push(p.url().split("/").pop() + ": " + e.message)));
  return ctx;
}
const ids = (page, sel) => page.$$eval(sel, (x) => x.map((t) => t.id));

(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  for (let i = 0; i < 50; i++) { try { if ((await fetch(BASE)).ok) break; } catch (e) {} await new Promise((r) => setTimeout(r, 100)); }
  const browser = await chromium.launch();
  try {
    console.log("월요일 대시보드");
    const c = await ctxAt(browser, MON), p = await c.newPage();
    await p.goto(BASE + "gj/dash.html");
    must((await ids(p, "#cardsToday .tile")).join() === "c_list,c_ship,c_yh", "월요일 오늘 카드 = 주간 리스트 · 내 업체 메일 · 연호");
    must(await p.$$eval("#cardsToday .tile .tag", (x) => x.length) === 3, "오늘 카드에 「오늘」 표시");
    must(await p.$$eval("#todo input", (x) => x.length) === 7, "오늘 할 일 7개 (월요일)");
    must((await p.getAttribute("#c_ship", "href")).includes("mode=mon&mine=1&who=nam"), "내 업체 메일 카드 = 내 업체만 · 남효주 설정");
    must(await p.$$eval("#allTools a", (x) => x.every((a) => a.href.includes("who=nam"))), "모든 도구 링크가 남효주 설정으로 열림");

    // 체크: 대시보드 → my.html
    await p.check('#todo input[data-k="1-0"]');
    await p.waitForFunction(() => /7개 중 1개/.test(document.getElementById("todoCount").textContent));
    must(/19개 중 1개/.test(await p.textContent("#progTodo")), "이번 주 진행에 체크 수");
    const m = await c.newPage(); await m.goto(BASE + "my.html?who=nam");
    must(await m.isChecked('.day input[data-k="1-0"]'), "대시보드에서 한 체크가 📅 이번 주 할 일에도 보임");
    // 체크: my.html → 대시보드
    await m.check('.day input[data-k="1-1"]');
    await p.reload();
    await p.waitForFunction(() => /7개 중 2개/.test(document.getElementById("todoCount").textContent));
    must(await p.isChecked('#todo input[data-k="1-1"]'), "📅 이번 주 할 일에서 한 체크가 대시보드에도 보임");

    // 이번 주 리스트 → 내 업체 메일 카드로 열면 자동으로 들어감
    console.log("이번 주 리스트");
    await p.setInputFiles("#wFile", LIST);
    await p.waitForFunction(() => /ship_sample\.xlsx/.test(document.getElementById("wDrop").textContent) && !!WeekFile.info());
    must((await p.getAttribute("#c_ship", "href")).includes("wf=1") && (await p.getAttribute("#c_yh", "href")).includes("wf=1"), "메일·연호 카드 주소에 자동 넣기 표시");
    const rows = await p.$$eval("#prog tr", (x) => x.map((r) => r.textContent));
    must(rows.length === 13, `이번 주 진행 표 ${rows.length - 1}줄`);
    must(rows.some((r) => /주간 리스트/.test(r) && /했음/.test(r)), "주간 리스트: 넣어 둔 리스트로 했음 표시");
    if (SHOT) await p.screenshot({ path: SHOT + "/dash_mon.png", fullPage: true });
    await p.click("#c_ship");
    await p.waitForURL(/index\.html/);
    await p.waitForFunction(() => /ship_sample\.xlsx/.test((document.getElementById("shipName") || {}).textContent || ""), null, { timeout: 30000 });
    must(true, "메일 작성기 선박리스트 칸에 넣어 둔 리스트가 들어감");
    must((await p.inputValue("#config")) === "config.xlsx", "메일 작성기가 남효주 설정 파일(config.xlsx)로 열림");
    await p.waitForFunction(() => document.getElementById("mineOnly").checked, null, { timeout: 15000 });
    must(true, "「내 업체만」이 켜져 있음");
    await c.close();

    console.log("수요일 · 토요일");
    const c2 = await ctxAt(browser, WED), p2 = await c2.newPage();
    await p2.goto(BASE + "gj/dash.html");
    const t2 = await ids(p2, "#cardsToday .tile");
    must(["c_inb", "c_wed", "c_ket", "c_yh"].every((k) => t2.includes(k)) && !t2.includes("c_list"), "수요일 오늘 카드 = " + t2.join(","));
    must((await p2.$$eval("#todo input", (x) => x.map((i) => i.dataset.k))).join() === "3-0,3-1,3-2,3-3", "수요일 오늘 할 일 4개");
    if (SHOT) await p2.screenshot({ path: SHOT + "/dash_wed.png", fullPage: true });
    await c2.close();
    const c3 = await ctxAt(browser, SAT), p3 = await c3.newPage();
    await p3.goto(BASE + "gj/dash.html");
    must(/쉬는 날/.test(await p3.textContent("#hello")) && (await p3.$$("#todo input")).length === 0, "토요일: 쉬는 날 안내, 체크 칸 없음");
    await c3.close();

    console.log("홈");
    const c4 = await ctxAt(browser, MON), h = await c4.newPage();
    await h.goto(BASE + "gj/index.html?who=kim");
    must(!(await h.$("#lnkDash")) && /출하 요청 메일 보내는 날/.test(await h.textContent("#todayBox")), "계장님 홈: 대시보드 링크 없음, 오늘 안내 그대로");
    must((await ids(h, "#cardsToday .flow"))[0] === "f_mon", "계장님 홈: 월요일 버튼 맨 위");
    await h.goto(BASE + "gj/index.html?who=nam");
    must((await h.getAttribute("#lnkDash", "href")) === "dash.html", "남효주 PC 홈: 📊 내 대시보드 링크");
    await c4.close();
  } finally { await browser.close(); srv.kill(); }
  if (errs.length) throw new Error("페이지 오류: " + errs.join(" / "));
  console.log("OK");
})().catch((e) => { console.error("FAIL:", e.message || e); process.exit(1); });
