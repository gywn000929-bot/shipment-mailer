// 이번 주 리스트 같이 쓰기(js/weekfile.js) 확인.
// 실행: 저장소 루트에서  LC_ALL=C.UTF-8 node tests/weekshare_e2e.js
// 확인하는 것
//  1) 올라간 이번 주 리스트(weeklist/current.json·xlsx)가 있으면 계장님 PC는 화면만 열어도 받아서 보관하고, 홈에 보인다
//  2) 지난 주에 올린 것은 받지 않는다 / 이 PC에 더 새 리스트가 있으면 덮어쓰지 않는다
//  3) 주간 리스트 화면에서 「계장님 PC에도 올리기」: 두 파일을 GitHub에 올린다(토큰은 이 PC에만). 계장님 화면엔 버튼이 없다
//  4) 열쇠가 틀리면 쉬운 말로 알려 준다
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const path = require("path"), fs = require("fs");
const ROOT = path.resolve(__dirname, "..");
const PORT = 8000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const LIST = fs.readFileSync(path.join(ROOT, "sample/ship_sample.xlsx"));
const NAME = "12월 3째주 선박 및 에어리스트의 건.xlsx";
const errs = [];
const must = (ok, msg) => { if (!ok) throw new Error(msg); console.log("  ✓ " + msg); };

async function ctxAt(browser, meta) {
  const ctx = await browser.newContext({ locale: "ko-KR", timezoneId: "Asia/Seoul" });
  await ctx.clock.install({ time: new Date("2026-12-17T10:00:00+09:00") });
  await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
  if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
  await ctx.route("**/weeklist/current.json*", (r) => (meta ? r.fulfill({ body: JSON.stringify(meta), contentType: "application/json" }) : r.fulfill({ status: 404, body: "" })));
  await ctx.route("**/weeklist/current.xlsx*", (r) => r.fulfill({ body: LIST, contentType: "application/octet-stream" }));
  await ctx.addInitScript(() => { try { localStorage.setItem("mailmaker_cfg", "config_kim.xlsx"); } catch (e) {} });
  ctx.on("page", (p) => p.on("pageerror", (e) => errs.push(p.url().split("/").pop() + ": " + e.message)));
  return ctx;
}

(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  for (let i = 0; i < 50; i++) { try { if ((await fetch(BASE)).ok) break; } catch (e) {} await new Promise((r) => setTimeout(r, 100)); }
  const browser = await chromium.launch();
  let fail = 0;
  try {
    const up = { wk: "2026-12-14", name: NAME, at: "2026-12-16T01:00:00.000Z" };
    console.log("1) 계장님 PC: 화면만 열면 올린 리스트를 받음");
    {
      const ctx = await ctxAt(browser, up), p = await ctx.newPage();
      await p.goto(BASE + "gj/kdash.html");
      await p.waitForFunction((n) => window.WeekFile && WeekFile.info() && WeekFile.info().name === n, NAME, { timeout: 15000 });
      must((await p.evaluate(() => WeekFile.info().used.shared)) === "2026-12-16T01:00:00.000Z", "받은 리스트는 올린 시각 그대로 보관");
      await p.waitForFunction((n) => document.getElementById("wDrop").textContent.includes(n), NAME);
      must(/올린 리스트를 받음/.test(await p.textContent("#wDrop")), "계장님 홈에 받은 리스트가 바로 보임");
      must((await p.evaluate(async () => (await WeekFile.load()).size)) === LIST.length, "받은 파일이 올린 파일과 같음");
      const m = await ctx.newPage(); await m.goto(BASE + "index.html?who=kim");
      await m.waitForSelector("#dropShip .wfUse", { state: "attached" }); must((await m.textContent("#dropShip .wfUse")).includes(NAME), "메일 작성기에 「↺ 이번 주 리스트」 버튼");
      await ctx.close();
    }
    console.log("2) 지난 주 것 · 이 PC가 더 새 것");
    {
      const ctx = await ctxAt(browser, { ...up, wk: "2026-12-07" }), p = await ctx.newPage();
      await p.goto(BASE + "gj/kdash.html"); await p.waitForTimeout(1500);
      must(!(await p.evaluate(() => WeekFile.info())), "지난 주에 올린 리스트는 받지 않음");
      await ctx.close();
      const c2 = await ctxAt(browser, up), q = await c2.newPage();
      await q.goto(BASE + "gj/kdash.html"); await q.waitForFunction(() => WeekFile.info());
      await q.evaluate(async () => WeekFile.save(new File([new Uint8Array([1, 2, 3])], "내가 고친 리스트.xlsx"), "mon", "2026-12-17T00:00:00.000Z"));
      await q.reload(); await q.waitForTimeout(1500);
      must((await q.evaluate(() => WeekFile.info().name)) === "내가 고친 리스트.xlsx", "이 PC에 더 새 리스트가 있으면 덮어쓰지 않음");
      await c2.close();
    }
    console.log("3) 남효주 PC: 계장님 PC에도 올리기");
    {
      const ctx = await ctxAt(browser, null), puts = [];
      let status = 201;
      await ctx.route("https://api.github.com/**", async (r) => {
        const q = r.request();
        if (q.method() === "GET") return r.fulfill({ status: status === 201 ? 404 : status, body: "{}" });
        puts.push({ url: q.url(), auth: q.headers().authorization, body: JSON.parse(q.postData()) });
        return r.fulfill({ status, body: "{}", contentType: "application/json" });
      });
      const k = await ctx.newPage(); await k.goto(BASE + "list.html?who=kim");
      must(!(await k.isVisible("#shareBox")), "계장님 화면에는 올리기 칸이 없음");
      const p = await ctx.newPage(); await p.goto(BASE + "list.html");
      must(await p.isVisible("#btnShare"), "남효주 화면에 「계장님 PC에도 올리기」");
      await p.evaluate(async (n) => { const b = await (await fetch("sample/ship_sample.xlsx")).arrayBuffer(); await WeekFile.save(new File([b], n), "list"); WeekFile.token("tok123"); }, NAME);
      await p.click("#btnShare");
      await p.waitForFunction(() => document.getElementById("btnShare").textContent.includes("올리기"));
      must(puts.length === 4 && /weeklist\/current\.xlsx$/.test(puts[0].url) && /weeklist\/current\.json$/.test(puts[1].url), "xlsx·json 두 파일을 올림");
      must(/weeklist\/history\/\d{4}-\d\d-\d\d\.xlsx$/.test(puts[2].url) && /weeklist\/history\/index\.json$/.test(puts[3].url), "주별 기록에도 같이 남김");
      must(puts.every((x) => x.auth === "Bearer tok123" && x.body.branch === "main"), "이 PC 열쇠로 main에 올림");
      must(Buffer.from(puts[0].body.content, "base64").equals(LIST), "올린 엑셀이 보관한 리스트와 같음");
      const meta = JSON.parse(Buffer.from(puts[1].body.content, "base64").toString("utf8"));
      must(meta.wk === "2026-12-14" && meta.name === NAME && !!meta.at, "정보 파일에 주·이름·시각");
      // 만들어 둔 리스트 파일을 골라 바로 올리기
      puts.length = 0; p.once("dialog", (d) => d.accept());
      const [fc] = await Promise.all([p.waitForEvent("filechooser"), p.click("#btnShareFile")]);
      await fc.setFiles({ name: "12월 3째주 선박 및 에어리스트의 건.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer: LIST });
      await p.waitForFunction(() => document.getElementById("btnShareFile").textContent.includes("파일로 올리기") && !document.getElementById("btnShareFile").disabled);
      must(puts.length === 4 && Buffer.from(puts[0].body.content, "base64").equals(LIST), "고른 리스트 파일을 그대로 올림");
      const meta2 = JSON.parse(Buffer.from(puts[1].body.content, "base64").toString("utf8"));
      must(meta2.name === "12월 3째주 선박 및 에어리스트의 건.xlsx" && meta2.wk === "2026-12-14", "고른 파일 이름으로 이번 주 리스트가 됨");
      must((await p.evaluate(() => WeekFile.info().name)) === "12월 3째주 선박 및 에어리스트의 건.xlsx", "이 PC에도 그 파일로 보관");
      status = 401; await p.click("#btnShare");
      await p.waitForFunction(() => /열쇠/.test(document.body.innerText) && document.getElementById("btnShare").textContent.includes("올리기"));
      must(/열쇠\(토큰\)가 맞지 않거나/.test(await p.evaluate(() => document.body.innerText)), "열쇠가 틀리면 쉬운 말로 알림");
      await ctx.close();
    }
    must(!errs.length, "화면 오류 없음" + (errs.length ? ": " + errs.join(" / ") : ""));
  } catch (e) { fail = 1; console.error("✗ " + e.message); }
  await browser.close(); srv.kill();
  console.log(fail ? "실패" : "모두 통과"); process.exit(fail);
})();
