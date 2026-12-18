// 계장님 대시보드(gj/kdash.html) 확인.
// 실행: 저장소 루트에서  LC_ALL=C.UTF-8 node tests/kim_dash_e2e.js [스크린샷 폴더]
// 확인하는 것
//  1) 요일마다 맨 위 「오늘」 문장과 버튼이 맞다 (월·목·수·토)
//  2) 이번 주 다섯 칸: 메일 작성기 기록(만든 메일·「보냈음」)과 회신 추적 기록으로 했음/덜 함/아직
//  3) 금요일 칸 「에어 컨펌 했음」 체크 = ✅ 오늘 할 일 화면과 같은 기록
//  4) 이번 주 리스트를 넣으면 월요일 메일·발주 점검 주소에 자동 넣기 표시, 모든 도구가 계장님 설정(who=kim)으로 열림
//  5) 계장님 홈·위쪽 메뉴에서 들어올 수 있고, 남효주 PC 메뉴에는 없음
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const path = require("path");
const ROOT = path.resolve(__dirname, "..");
const PORT = 8000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const SHOT = process.argv[2] || "";
const LIST = path.join(ROOT, "sample/ship_sample.xlsx");
const at = (d) => new Date(`2026-12-${d}T10:00:00+09:00`);
const errs = [];
const must = (ok, msg) => { if (!ok) throw new Error(msg); console.log("  ✓ " + msg); };
const SEED = () => { const a = "2026-12-14T02:00:00.000Z";
  localStorage.setItem("mailmaker_cfg", "config_kim.xlsx");
  if (localStorage.getItem("seeded")) return; localStorage.setItem("seeded", "1");
  localStorage.setItem("mailmaker_hist_v2", JSON.stringify([{ keys: ["ship|2026-12-14|A"], at: a, sent: true }, { keys: ["ship|2026-12-14|B"], at: a, sent: true }, { keys: ["ship|2026-12-14|C"], at: a, sent: false },
    { keys: ["po|123"], at: "2026-12-17T02:00:00.000Z", sent: true }]));
  localStorage.setItem("gj_replies_v1", JSON.stringify({ "2026-12-14": { rows: [{ s: 0 }, { s: 1 }, { s: 1 }] } })); };

async function ctxAt(browser, when, seed, vp) {
  const ctx = await browser.newContext({ viewport: vp || { width: 1280, height: 900 }, locale: "ko-KR", timezoneId: "Asia/Seoul" });
  await ctx.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" }));   // 저장소에 실제로 올린 이번 주 리스트는 이 점검에 쓰지 않음
  await ctx.clock.install({ time: when });
  await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
  if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
  await ctx.addInitScript(seed ? SEED : () => localStorage.setItem("mailmaker_cfg", "config_kim.xlsx"));
  ctx.on("page", (p) => p.on("pageerror", (e) => errs.push(p.url().split("/").pop() + ": " + e.message)));
  return ctx;
}
const txt = (p, sel) => p.textContent(sel).then((s) => s.replace(/\s+/g, " ").trim());

(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  for (let i = 0; i < 50; i++) { try { if ((await fetch(BASE)).ok) break; } catch (e) {} await new Promise((r) => setTimeout(r, 100)); }
  const browser = await chromium.launch();
  try {
    console.log("월요일, 기록 없음");
    const c1 = await ctxAt(browser, at(14), false), p1 = await c1.newPage();
    await p1.goto(BASE + "gj/kdash.html");
    must(/월요일 메일 보내는 날/.test(await txt(p1, "#hello")), "월요일 안내 문장");
    must((await p1.$$eval("#todayJobs a", (x) => x.map((a) => a.id))).join() === "go_mon", "월요일 버튼 = 월요일 메일 하나");
    must((await p1.$$eval(".day", (x) => x.map((e) => e.dataset.d))).join() === "1,2,3,4,5" && (await p1.getAttribute(".day.now", "data-d")) === "1", "이번 주 다섯 칸, 오늘 칸 = 월");
    must(await p1.$$eval("main a[href^='../']", (x) => x.length > 0 && x.every((a) => a.getAttribute("href").includes("who=kim"))), "도구 링크가 모두 계장님 설정으로 열림");
    if (SHOT) await p1.screenshot({ path: SHOT + "/kdash_mon_empty.png", fullPage: true });
    console.log("이번 주 리스트");
    await p1.setInputFiles("#wFile", LIST);
    await p1.waitForFunction(() => /ship_sample\.xlsx/.test(document.getElementById("wDrop").textContent) && !!WeekFile.info());
    must((await p1.getAttribute("#go_mon", "href")).includes("wf=1") && (await p1.getAttribute("#n_ord", "href")).includes("wf=1"), "월요일 메일·발주 점검 주소에 자동 넣기 표시");
    await c1.close();

    console.log("목요일, 기록 있음");
    const c2 = await ctxAt(browser, at(17), true), p2 = await c2.newPage();
    await p2.goto(BASE + "gj/kdash.html");
    must(/회신 확인하고 주문서 메일/.test(await txt(p2, "#hello")), "목요일 안내 문장");
    must((await p2.$$eval("#todayJobs a", (x) => x.map((a) => a.id))).join() === "go_rep,go_po", "목요일 버튼 = 회신 확인 · 주문서 메일");
    must(/덜 함/.test(await txt(p2, "#r1_mon")) && /3통 중 2통 보냈음/.test(await txt(p2, "#r1_mon")), "월 칸: 3통 중 2통 보냈음 = 덜 함");
    must(/회신 기다리는 곳 1곳/.test(await txt(p2, "#r4_rep")), "목 칸: 회신 기다리는 곳 1곳");
    must(/했음/.test(await txt(p2, "#r4_po")), "목 칸: 주문서 메일 했음");
    if (SHOT) await p2.screenshot({ path: SHOT + "/kdash_thu.png", fullPage: true });
    console.log("에어 컨펌 체크 ↔ 오늘 할 일");
    await p2.check("#airTick");
    must(await p2.$eval('.day[data-d="5"]', (e) => e.classList.contains("done")), "금요일 칸 했음으로 바뀜");
    const t = await c2.newPage(); await t.goto(BASE + "gj/today.html");
    must(await t.isChecked('input[data-k="5-0"]'), "✅ 오늘 할 일의 금요일 에어 컨펌 칸도 체크됨");
    await c2.close();

    console.log("수요일 · 토요일 · 휴대폰 폭");
    const c3 = await ctxAt(browser, at(16), true), p3 = await c3.newPage();
    await p3.goto(BASE + "gj/kdash.html");
    must(/정해진 일이 없어요/.test(await txt(p3, "#hello")) && await p3.$$eval("#todayJobs a.quiet", (x) => x.length) === 2, "수요일: 정해진 일 없음 + 조용한 버튼 2개");
    await c3.close();
    const c4 = await ctxAt(browser, at(19), true), p4 = await c4.newPage();
    await p4.goto(BASE + "gj/kdash.html");
    must(/쉬는 날/.test(await txt(p4, "#hello")) && !(await p4.isVisible("#todayJobs")) && !(await p4.$(".day.now")), "토요일: 쉬는 날, 버튼 없음, 오늘 칸 없음");
    await c4.close();
    const c5 = await ctxAt(browser, at(17), true, { width: 390, height: 844 }), p5 = await c5.newPage();
    await p5.goto(BASE + "gj/kdash.html");
    must(await p5.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1), "휴대폰 폭에서 옆으로 넘치지 않음");
    if (SHOT) await p5.screenshot({ path: SHOT + "/kdash_thu_phone.png", fullPage: true });
    await c5.close();

    console.log("들어오는 길");
    const c6 = await ctxAt(browser, at(15), false), h = await c6.newPage();
    await h.goto(BASE + "gj/index.html?who=kim");
    must((await h.getAttribute("#lnkKDash", "href")) === "kdash.html", "계장님 홈 오늘 상자에 📊 내 대시보드 링크");
    must((await h.$$eval("nav a", (x) => x.map((a) => a.getAttribute("href"))))[1] === "kdash.html", "계장님 위쪽 메뉴 두 번째 = 내 대시보드");
    await h.goto(BASE + "gj/index.html?who=nam");
    must(!(await h.$("#lnkKDash")) && !(await h.$$eval("nav a", (x) => x.map((a) => a.getAttribute("href")))).includes("kdash.html"), "남효주 PC 홈·메뉴에는 계장님 대시보드 없음");
    await c6.close();
  } finally { await browser.close(); srv.kill(); }
  if (errs.length) throw new Error("페이지 오류: " + errs.join(" / "));
  console.log("OK");
})().catch((e) => { console.error("FAIL:", e.message || e); process.exit(1); });
