// 도구끼리 자료 이어주기 확인 (입고 파일 · 주간 리스트 · 오늘 메일 정리 · 요청·입고 대조).
// 실행: 저장소 루트에서  LC_ALL=C.UTF-8 node tests/tool_links_e2e.js
// 확인하는 것
//  1) 이번 주 리스트가 보관돼 있으면 입고 파일 화면에 「이번 주 리스트 넣기」가 나오고, 누르면 업체별로 나뉜다
//  2) 메일 본문 표(엑셀에서 복사한 글자, Outlook에서 복사한 표)를 붙여 넣으면 업체·요청·회신 수량이 읽힌다
//  3) 메일에서 받은 업체 회신 엑셀이 입고 파일 화면으로 바로 들어간다(PDF는 목록에 안 나옴). 메일 작성기 프로그램은 흉내 낸다
//  4) 요청·입고 대조 화면에 부족 품목이 보이고 엑셀로 받아진다
//  5) 주간 리스트를 만들면 이번 주 리스트로 보관된다, 오늘 메일 정리의 입고 파일 링크는 엑셀에만
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const http = require("http");
const fs = require("fs");
let bridge = null;
const path = require("path");
const ROOT = path.resolve(__dirname, "..");
const PORT = 8000 + Math.floor(Math.random() * 900), BASE = `http://127.0.0.1:${PORT}/`;
const errs = [];
const must = (ok, msg) => { if (!ok) throw new Error(msg); console.log("  ✓ " + msg); };
const waitCfg = (p) => p.waitForFunction(() => typeof CONFIG !== "undefined" && !!CONFIG, null, { timeout: 30000 });

(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT), "--bind", "127.0.0.1"], { cwd: ROOT, stdio: "ignore" });
  for (let i = 0; i < 50; i++) { try { if ((await fetch(BASE)).ok) break; } catch (e) {} await new Promise((r) => setTimeout(r, 100)); }
  const browser = await chromium.launch();
  try {
    const ctx = await browser.newContext({ viewport: { width: 1400, height: 1000 }, locale: "ko-KR", timezoneId: "Asia/Seoul", acceptDownloads: true });
    await ctx.route("**/weeklist/**", (r) => r.fulfill({ status: 404, body: "" }));   // 저장소에 실제로 올린 이번 주 리스트는 이 점검에 쓰지 않음
    await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
    if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
    ctx.on("page", (p) => p.on("pageerror", (e) => errs.push(p.url().split("/").pop() + ": " + e.message)));

    // ── 준비: 업체 칸(거래처명(매칭))이 있는 이번 주 리스트를 이 PC에 보관해 둔다 (주간 리스트 화면이 만드는 양식)
    console.log("1) 입고 파일: 이번 주 리스트 넣기");
    const p = await ctx.newPage();
    await p.goto(BASE + "inbound.html"); await waitCfg(p);
    must(await p.$$eval("#dropIn .wfUse", (x) => x.length) === 0, "보관한 리스트가 없으면 버튼이 없음");
    await p.evaluate(async () => {
      const wb = XLSX.read(await (await fetch("sample/ship_sample.xlsx")).arrayBuffer(), { type: "array" }), ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null }), h = rows.findIndex((r) => (r || []).includes("ITEM CD"));
      rows[h].push("거래처명(매칭)"); let n = 0; for (let i = h + 1; i < rows.length; i++) if (rows[i] && rows[i][1]) rows[i].push(["태양기전", "대아산업"][n++ % 2]);
      const out = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(out, XLSX.utils.aoa_to_sheet(rows), "선박");
      await WeekFile.save(new File([XLSX.write(out, { type: "array", bookType: "xlsx" })], "12월 3째주 선박 및 에어리스트의 건.xlsx"), "list");
    });
    await p.reload(); await waitCfg(p);
    await p.waitForSelector("#dropIn .wfUse", { timeout: 10000 });
    must(await p.$$eval("#jstWeeklyRow .wfUse", (x) => x.length) === 1, "JST 주간 칸에도 버튼");
    await p.click("#dropIn .wfUse");
    await p.waitForFunction(() => INB.items.length >= 2, null, { timeout: 15000 });
    const split = await p.evaluate(() => INB.items.map((it) => `${it.vendor} ${it.rows.length}줄`));
    must(split.length === 2, `업체별로 나뉨: ${split.join(", ")}`);

    console.log("2) 메일 본문 표 붙여넣기");
    const tsv = await p.evaluate(() => { const it = INB.items.find((x) => x.vendor === "태양기전");
      return ["Fac\tITEM CD\tMAKER\tITEM NM\t" + it.etd + "\t출하수량", ...it.rows.map((r, i) => [r.fac, r.cd, r.maker, r.nm, r.req.toLocaleString(), (i === 0 ? r.req - 100 : r.req).toLocaleString()].join("\t"))].join("\n"); });
    await p.evaluate(() => { INB.items.length = 0; renderInbound(); document.getElementById("bpBox").open = true; });
    await p.fill("#bpPaste", tsv);
    await p.waitForFunction(() => /표 1:/.test(document.getElementById("bpMsg").textContent), null, { timeout: 5000 });
    await p.click("#btnBpAdd");
    const got = await p.evaluate(() => INB.items.map((it) => ({ v: it.vendor, req: it.rows[0].req, recv: it.rows[0].recv, n: it.rows.length })));
    must(got.length === 1 && got[0].v === "태양기전", `품목으로 업체를 짐작: ${got[0] && got[0].v}`);
    must(got[0].recv === got[0].req - 100, `회신 수량 읽음: 요청 ${got[0].req} · 회신 ${got[0].recv}`);
    const rp = await p.evaluate(() => Object.values(JSON.parse(localStorage.getItem("gj_replies_v1") || "{}"))[0]);
    must(rp && rp.rows.some((r) => r.v === "태양기전" && r.s === 2), "회신 추적에 「일부 불가」로 반영");

    // Outlook에서 복사한 표(HTML): 선박 표와 에어 표가 한 메일에
    await p.evaluate(() => { INB.items.length = 0; renderInbound(); });
    await p.selectOption("#bpVendor", "필룩스");
    await p.evaluate(() => {
      const html = `<table><tr><td>Fac</td><td>ITEM CD</td><td>MAKER</td><td>ITEM NM</td><td>ETD 20-NOV-26</td><td>회신</td></tr><tr><td>F1</td><td>AB-100</td><td>MOLEX</td><td>CONN</td><td>1,000</td><td>800</td></tr></table>`
        + `<p>에어</p><table><tr><td>FAC</td><td>Item cd</td><td>Maker</td><td>Part Name</td><td>Purchase request</td><td>NEED ETD</td><td>출하 가능</td></tr><tr><td>A</td><td>MX-1</td><td>MOLEX</td><td>CONN6</td><td>1,200</td><td>2026-11-25</td><td>불가</td></tr></table>`;
      const dt = new DataTransfer(); dt.setData("text/html", html); dt.setData("text/plain", "Fac\tITEM CD");
      const ta = document.getElementById("bpPaste"); ta.value = "Fac\tITEM CD"; ta.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true }));
    });
    await p.waitForFunction(() => /표 2:/.test(document.getElementById("bpMsg").textContent), null, { timeout: 5000 });
    await p.click("#btnBpAdd");
    const two = await p.evaluate(() => INB.items.map((it) => ({ v: it.vendor, r: it.rows.map((x) => [x.req, x.recv]) })));
    must(two.length === 2 && two[0].v === "필룩스" && two[0].r[0][1] === 800, "Outlook 표: 선박 표 회신 800");
    must(two[1].r[0][0] === 1200 && two[1].r[0][1] === null, "Outlook 표: 에어 표 「불가」는 빈칸으로");

    console.log("3) 메일에서 받은 회신 엑셀 바로 넣기 (메일 작성기 프로그램은 흉내)");
    const reply = await p.evaluate(() => { const ws = XLSX.utils.aoa_to_sheet([["Fac", "ITEM CD", "MAKER", "ITEM NM", "ETD 20-NOV-26", "입고수량"], ["F1", "ZZ-1", "MOLEX", "CONN", 100, 90]]);
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Sheet1"); return Array.from(new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx" }))); });
    const today = { ok: true, today: { generated: "12/17 08:30", mails: [{ type: "vendor_reply", vendor: "필룩스", received: "2026-12-17 08:10",
      files: [{ name: "필룩스 회신.xlsx", id: "1217_필룩스_필룩스 회신.xlsx" }, { name: "견적.pdf", id: "1217_필룩스_견적.pdf" }] }] } };
    // 메일 작성기 프로그램 흉내: 이 PC에 작은 서버를 띄운다 (진짜와 같은 8765~8769 칸)
    bridge = http.createServer((req, res) => { const u = new URL(req.url, "http://127.0.0.1");
      const send = (code, body, type) => { res.writeHead(code, { "Content-Type": type, "Access-Control-Allow-Origin": "*", "Access-Control-Allow-Private-Network": "true" }); res.end(body); };
      if (u.pathname === "/api/ping") return send(200, JSON.stringify({ app: "mailmaker" }), "application/json");
      if (u.pathname === "/api/inbox/today") return send(200, JSON.stringify(today), "application/json");
      if (u.pathname === "/api/inbox/file") return send(200, Buffer.from(reply), "application/octet-stream");
      const f = path.join(ROOT, decodeURIComponent(u.pathname));   // 그 밖의 주소는 화면 파일 (진짜 프로그램처럼 같은 주소에서 화면을 연다)
      if (!f.startsWith(ROOT) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) return send(404, "", "text/plain");
      const ext = path.extname(f).toLowerCase();
      send(200, fs.readFileSync(f), { ".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8", ".css": "text/css", ".json": "application/json" }[ext] || "application/octet-stream"); });
    for (const port of [8765, 8766, 8767, 8768, 8769]) {
      const ok = await new Promise((r) => { bridge.once("error", () => r(false)); bridge.listen(port, "127.0.0.1", () => r(true)); });
      if (ok) break;
    }
    must(!!bridge.address(), "흉내 낸 메일 작성기 프로그램이 " + (bridge.address() || {}).port + " 칸에 켜짐");
    const q = await ctx.newPage(), qlog = [];
    q.on("console", (m) => { if (m.type() === "error" || m.type() === "warning") qlog.push(m.text().slice(0, 300)); });
    // 진짜 PC에서는 브라우저가 「로컬 네트워크 접근」을 묻고 사람이 [허용]을 누른다. 점검용 브라우저는 누를 사람이 없어 막히므로 이 화면에서만 그 표시를 뺀다
    await q.addInitScript(() => { const f = window.fetch.bind(window);
      window.fetch = (u, o) => { if (o && "targetAddressSpace" in o) { o = { ...o }; delete o.targetAddressSpace; } return f(u, o); }; });
    // 브라우저는 다른 포트의 127.0.0.1 로 가는 요청을 막으므로, 진짜 메일 작성기처럼 그 프로그램 주소에서 화면을 연다
    await q.goto(`http://127.0.0.1:${bridge.address().port}/inbound.html?inbox=` + encodeURIComponent("1217_필룩스_필룩스 회신.xlsx") + "&slot=in");
    await q.waitForFunction(() => typeof INB !== "undefined" && INB.items.length > 0, null, { timeout: 30000 })
      .catch(async (e) => { throw new Error(e.message + " / 화면 안내: " + (await q.textContent("#ibMsg").catch(() => "?")) + " / 알림: " + (await q.textContent("#toast").catch(() => "?")) + " / 콘솔: " + qlog.join(" | ") + " / 오류: " + errs.join(" | ")); });
    must(await q.evaluate(() => INB.items[0].file === "필룩스 회신.xlsx" && INB.items[0].rows[0].recv === 90), "오늘 메일 정리의 「입고 파일에 넣기」 링크로 회신 엑셀이 들어감");
    await q.evaluate(() => { INB.items.length = 0; renderInbound(); });
    await q.click("#ibBtn");
    await q.waitForSelector("#ibList button[data-ib]", { timeout: 15000 });
    const listed = await q.$$eval("#ibList button[data-ib]", (x) => x.map((b) => b.dataset.ib));
    must(listed.length === 1 && listed[0].endsWith(".xlsx"), "📧 목록에는 엑셀만 (PDF 빠짐)");
    await q.click("#ibList button[data-ib]");
    await q.waitForFunction(() => INB.items.length === 1, null, { timeout: 15000 });
    must(true, "목록의 「넣기」로 회신 엑셀이 들어감");
    await q.close();

    console.log("4) 요청·입고 대조");
    const t = await ctx.newPage();
    await t.goto(BASE + "gj/track.html");
    await t.waitForFunction(() => document.querySelectorAll("#tbl tr.k1, #tbl tr.k2").length > 0, null, { timeout: 30000 });
    const k = await t.evaluate(() => ({ ok: document.querySelectorAll("#tbl tr.k1").length, short: document.querySelectorAll("#tbl tr.k2").length, none: document.querySelectorAll("#tbl tr.k0").length, cnt: document.getElementById("cnt").textContent }));
    must(k.short >= 1 && k.ok >= 1 && k.none >= 1, `일치 ${k.ok} · 부족 ${k.short} · 회신 없음 ${k.none} (${k.cnt})`);
    await t.selectOption("#flt", "23");
    must(await t.$$eval("#tbl tr.k1, #tbl tr.k0", (x) => x.length) === 0, "「부족·초과만」을 고르면 일치·회신 없음 줄은 숨김");
    const [dl] = await Promise.all([t.waitForEvent("download"), t.click("#xl")]);
    must(/^요청입고대조_\d{8}\.xlsx$/.test(dl.suggestedFilename()), "엑셀로 받기: " + dl.suggestedFilename());
    must(await t.evaluate(() => GJ_PAGES.some(([h]) => h === "track.html")), "업무 도우미 메뉴에 들어 있음");

    console.log("5) 주간 리스트 보관 · 오늘 메일 정리 링크");
    const l = await ctx.newPage();
    await l.goto(BASE + "list.html"); await l.waitForFunction(() => typeof keepWeekList === "function" && !!window.WeekFile, null, { timeout: 30000 });
    await l.evaluate(async () => { await WeekFile.clear(); BUILD.out = {}; window.listFileName = () => "12월 4째주 선박 및 에어리스트의 건.xlsx"; window.listBytes = async () => new Uint8Array([80, 75, 3, 4]); await keepWeekList(); });
    must(/보관했습니다/.test(await l.textContent("#bdKept")) && (await l.evaluate(() => WeekFile.info().name)).startsWith("12월 4째주"), "리스트를 만들면 이번 주 리스트로 보관");
    const d = await ctx.newPage();
    await d.goto(BASE + "today.html"); await d.waitForFunction(() => typeof tdGoLink === "function", null, { timeout: 30000 });
    const links = await d.evaluate(() => { TD.data = Object.assign(TD.data || {}, { types: [{ key: "vendor_reply", page: "inbound.html", slot: "in" }] });
      return [tdGoLink({ type: "vendor_reply" }, { id: "a", name: "회신.xlsx" }), tdGoLink({ type: "vendor_reply" }, { id: "b", name: "견적.pdf" })]; });
    must(/inbound\.html\?inbox=a&slot=in/.test(links[0]) && links[1] === "", "업체 회신 엑셀에만 「입고 파일에 넣기」 링크");
  } finally {
    await browser.close(); srv.kill(); if (bridge) bridge.close();
  }
  if (errs.length) { console.error("페이지 오류: " + errs.join(" / ")); process.exit(1); }
  console.log("\n모두 통과");
})().catch((e) => { console.error("✗ " + e.message); process.exit(1); });
