// 주간 리스트(선박 및 에어리스트) 엑셀을 웹 도구(list.html · js/build.js)로 그대로 만든다.
// Claude가 리스트를 만들어 달라는 요청을 받으면 파이썬 등으로 직접 짜지 말고 이 스크립트를 쓴다.
// (직접 짠 코드가 지난 ETD 열을 빼거나 파일 이름 규칙을 어겨 4주치가 빠진 일이 있었다)
//
// 사용: 저장소 루트에서
//   LC_ALL=C.UTF-8 node .claude/skills/shipment-mailer-work/scripts/build_list.js <출력폴더> <입력 엑셀...>
// 입력: 공장별 선박 요청 파일(F1·F2·F5, 파일 이름에 F1/F2/F5가 있어야 공장을 안다), 에어 리포트, Balance/Stock, 거래처 표 등
// 출력: <출력폴더>/<N월 N째주 선박 및 에어리스트의 건.xlsx>, 그리고 ETD 열·공장별 줄 수·안내 문구를 화면에 찍는다.
const { chromium } = require("playwright");
const { spawn } = require("child_process");
const path = require("path"), fs = require("fs");

(async () => {
  const [out, ...files] = process.argv.slice(2);
  if (!out || !files.length) { console.error("사용: node build_list.js <출력폴더> <입력 엑셀...>"); process.exit(2); }
  const root = path.resolve(__dirname, "../../../.."), port = 8800 + Math.floor(Math.random() * 100);
  const srv = spawn("python3", ["-m", "http.server", String(port)], { cwd: root, stdio: "ignore" });
  await new Promise((r) => setTimeout(r, 800));
  const b = await chromium.launch();
  try {
    const p = await b.newPage({ acceptDownloads: true }), errs = [];
    p.on("pageerror", (e) => errs.push(e.message));
    await p.goto(`http://localhost:${port}/list.html`);
    await p.waitForFunction(() => typeof XLSX !== "undefined" && typeof buildLists === "function", null, { timeout: 30000 });
    await p.setInputFiles("#bdFiles", files.map((f) => path.resolve(f)));
    await p.waitForFunction(() => !document.getElementById("btnBuild").disabled, null, { timeout: 30000 });
    const inputs = await p.evaluate(() => BUILD.inputs.map((x) => `${x.kind}${x.slot ? "(" + x.slot + ")" : ""}${x.fac ? "(" + x.fac + ")" : ""}: ${x.file}`));
    await p.click("#btnBuild");
    await p.waitForFunction(() => BUILD.out || document.querySelector("#log .err, .err"), null, { timeout: 30000 }).catch(() => {});
    const o = await p.evaluate(() => BUILD.out && { etd: BUILD.out.etd, notes: BUILD.out.notes, air: BUILD.out.air.length,
      ship: BUILD.out.ship.reduce((m, r) => ((m[r.fac] = (m[r.fac] || 0) + 1), m), {}) });
    if (!o) throw new Error("리스트를 만들지 못했습니다. " + errs.join(" / "));
    fs.mkdirSync(out, { recursive: true });
    const [dl] = await Promise.all([p.waitForEvent("download"), p.click("#btnBuildDl")]);
    const dest = path.join(out, dl.suggestedFilename()); await dl.saveAs(dest);
    console.log("넣은 파일:\n  " + inputs.join("\n  "));
    console.log(`ETD 열 ${o.etd.length}개: ${o.etd.join(", ")}`);
    console.log(`선박 줄: ${JSON.stringify(o.ship)} / 에어 줄: ${o.air}`);
    if (o.notes.length) console.log("안내:\n  " + o.notes.join("\n  "));
    if (errs.length) console.log("화면 오류: " + errs.join(" / "));
    console.log("저장: " + dest);
  } finally { await b.close(); srv.kill(); }
})().catch((e) => { console.error(e.message); process.exit(1); });
