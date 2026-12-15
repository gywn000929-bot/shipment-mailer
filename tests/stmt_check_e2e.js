// 거래명세서 대조(stmt-check.html) 화면 점검
// 실행: python tests/make_stmt_fixture.py /tmp/stmt && LC_ALL=C.UTF-8 node tests/stmt_check_e2e.js /tmp/stmt [실제 명세서 파일...]
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const path = require("path");
const fs = require("fs");
const FX = process.argv[2] || "/tmp/stmt", EXTRA = process.argv.slice(3);
const PORT = 8100 + Math.floor(Math.random() * 800);
(async () => {
  const srv = spawn("python3", ["-m", "http.server", String(PORT)], { cwd: path.join(__dirname, ".."), stdio: "ignore" });
  await new Promise((r) => setTimeout(r, 800));
  const browser = await chromium.launch();
  const ctx = await browser.newContext({ acceptDownloads: true });
  // CDN이 막힌 곳에서 확인할 때: XLSX_LOCAL=…/xlsx.bundle.js PDFJS_LOCAL=…/pdfjs-dist/build 폴더
  if (process.env.XLSX_LOCAL) await ctx.route("**/xlsx.bundle.js", (r) => r.fulfill({ path: process.env.XLSX_LOCAL, contentType: "text/javascript" }));
  if (process.env.PDFJS_LOCAL) await ctx.route(/pdf(\.worker)?\.min\.js$/, (r) => r.fulfill({ path: path.join(process.env.PDFJS_LOCAL, r.request().url().includes("worker") ? "pdf.worker.min.js" : "pdf.min.js"), contentType: "text/javascript" }));
  await ctx.route(/pretendard|fonts\./, (r) => r.fulfill({ body: "", contentType: "text/css" }));
  const page = await ctx.newPage();
  const errs = []; page.on("pageerror", (e) => errs.push(e.message));
  try {
    await page.goto(`http://127.0.0.1:${PORT}/stmt-check.html`);
    await page.setInputFiles("#scErpFiles", path.join(FX, "입고.xlsx"));
    await page.waitForFunction(() => SC.erp.length > 0);
    await page.setInputFiles("#scTblFiles", path.join(FX, "명보 연동단가표.xlsx"));
    await page.waitForFunction(() => SC.tables.length > 0);
    await page.fill("#scDongga", "18384"); await page.dispatchEvent("#scDongga", "change");
    await page.setInputFiles("#scStmtFiles", [path.join(FX, "stmt_feelux.txt"), path.join(FX, "stmt_mb.txt"), ...EXTRA]);
    await page.waitForFunction((n) => SC.stmts.length >= n, 2 + EXTRA.length, { timeout: 180000 });
    await page.check("#scAll");
    const v = await page.evaluate(() => SC.view.map((g) => ({ st: g.st, v: g.vendor, code: g.code, name: g.erpName, sq: g.sq, eq: g.eq, sp: g.sprices, ep: g.eprices, tp: g.tprice })));
    console.log(v.map((g) => `${g.st.padEnd(7)} ${g.v} | ${g.code} ${g.name} | 명세서 ${g.sq} @${g.sp} | 입고 ${g.eq} @${g.ep} | 단가표 ${g.tp ?? ""}`).join("\n"));
    const want = (cond, msg) => { if (!cond) throw new Error(msg); };
    const by = (code) => v.find((g) => g.code === code) || {};
    want(by("S170-500170").st === "qty", "필룩스 TR 36*23*15 G5A RED 수량 다름이 안 잡힘");
    want(by("S170-500390").st === "nostmt", "명세서에 없는 입고가 안 잡힘");
    want(by("S010-006820").st === "price" && by("S010-006820").tp === 340, "명보 339 ↔ 340 단가 다름이 안 잡힘");
    want(by("S170-500210").st === "ok" && by("S170-500210").sq === 1200, "같은 품목 두 줄 합산이 틀림");
    for (const c of ["S170-500040", "S170-500290", "S170-500530", "S170-500250", "S170-500300", "S170-500220"]) want(by(c).st === "ok", c + " 가 일치가 아님: " + by(c).st);
    want(by("S170-500250").eq === 30000, "기간 밖 입고가 섞임");
    const dl = page.waitForEvent("download"); await page.click("#btnScDl"); const f = await dl;
    want(/거래명세서_대조/.test(f.suggestedFilename()), "엑셀 이름");
    const dls = []; page.on("download", (d) => dls.push(d.suggestedFilename()));
    await page.click("#btnScMail"); await page.waitForTimeout(800);
    const mail = await page.textContent("#scMailPrev");
    want(/거래명세서 단가 339 \/ 단가표 340/.test(mail), "명보 확인 메일 문구: " + mail);
    want(/안녕하세요/.test(mail), "메일은 안녕하세요로 시작");
    await page.screenshot({ path: path.join(FX, "stmt-check.png"), fullPage: true });
    if (errs.length) throw new Error("페이지 오류: " + errs.join(" / "));
    console.log("PASS", dls.join(", "));
  } catch (e) { console.error("FAIL", e.message); process.exitCode = 1; }
  finally { await browser.close(); srv.kill(); }
})();
