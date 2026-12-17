/* 업무 도우미 화면(gj/) 공통 — 홈(gj/index.html)은 남효주·계장님이 같이 쓴다: 위쪽 메뉴, 날짜·주차, 복사, 저장, 설정 파일 읽기 */
"use strict";
const GJ_PAGES = [
  ["index.html", "🏠 홈"], ["usage.html", "📘 사용법"], ["today.html", "✅ 오늘 할 일"], ["sent.html", "📨 보낸 메일"], ["replies.html", "💬 회신 추적"], ["track.html", "🧾 요청·입고 대조"], ["look.html", "🔍 업체별 품목"], ["diff.html", "🔀 리스트 비교"],
  ["mails.html", "✉ 메일 문안"], ["vendors.html", "🏢 업체 카드"], ["notes.html", "📝 업체 메모"],
  ["calendar.html", "📅 달력"], ["closing.html", "📋 월말 마감"], ["calc.html", "🧮 계산기"], ["words.html", "📖 용어"],
  ["report.html", "📊 주간 보고"], ["away.html", "🏖 부재 인수인계"], ["help.html", "🆘 막힐 때"], ["print.html", "🖨 한 장 요약"],
];
/* 누구 PC인지(주소 ?who=kim|nam → 아니면 메일 작성기에서 고른 설정 파일). 계장님 PC는 위쪽 메뉴를 자주 쓰는 것만(홈 · 내 대시보드 · 오늘 할 일 · 회신 · 업체 · 막힐 때) */
const GJ_WHO = (() => { const q = new URLSearchParams(location.search).get("who"); if (q === "kim" || q === "nam") return q; try { return localStorage.getItem("mailmaker_cfg") === "config_kim.xlsx" ? "kim" : "nam"; } catch (e) { return "nam"; } })();
const GJ_NAV_KIM = ["index.html", "kdash.html", "today.html", "replies.html", "vendors.html", "help.html"];
/* 남효주 PC 위쪽 메뉴: 홈 · 내 대시보드 · 자주 여는 화면만(나머지는 홈의 「더 보기」) */
const GJ_NAV_NAM = ["index.html", "dash.html", "sent.html", "replies.html", "vendors.html", "help.html"];
const GJ_NAV_TITLE = { "dash.html": "📊 내 대시보드", "kdash.html": "📊 내 대시보드" };   // kdash = 계장님 대시보드
const TOOL = (p) => "../" + p;   // 실제 메일·엑셀을 만드는 화면(한 단계 위 폴더)
const $g = (id) => document.getElementById(id);
const escG = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const p2 = (n) => String(n).padStart(2, "0");
const KO_DAY = "일월화수목금토";
const ymdG = (d) => `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`;
const mondayG = (d = new Date()) => { const x = new Date(d); x.setHours(0, 0, 0, 0); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return x; };
const addD = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
const koMD = (d) => `${d.getMonth() + 1}/${d.getDate()}(${KO_DAY[d.getDay()]})`;
const koFull = (d) => `${d.getMonth() + 1}월 ${d.getDate()}일(${KO_DAY[d.getDay()]})`;
/* 주차: 메일 작성기와 같은 규칙(그 주 목요일이 속한 달, 목요일 날짜 ÷ 7 올림) */
const weekOf = (d) => { const thu = addD(mondayG(d), 3); return [thu.getMonth() + 1, Math.ceil(thu.getDate() / 7)]; };
const weekText = (d) => { const [m, w] = weekOf(d); return `${m}월 ${w}주`; };
const lsG = {
  get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} },
};
let gjToastT = null;
function gjToast(m) { let t = $g("gjToast"); if (!t) { t = document.createElement("div"); t.id = "gjToast"; t.className = "toast"; document.body.appendChild(t); } t.textContent = m; t.classList.add("show"); clearTimeout(gjToastT); gjToastT = setTimeout(() => t.classList.remove("show"), 2200); }
async function gjCopy(text, msg = "복사했습니다") {
  try { await navigator.clipboard.writeText(text); gjToast(msg); }
  catch (e) { const ta = document.createElement("textarea"); ta.value = text; document.body.appendChild(ta); ta.select(); try { document.execCommand("copy"); gjToast(msg); } catch (e2) { gjToast("복사하지 못했습니다. 직접 선택해 복사하세요"); } ta.remove(); }
}
/* 위쪽 머리 + 메뉴 */
function gjHeader(title, sub) {
  const here = location.pathname.split("/").pop() || "index.html";
  const top = document.createElement("div"); top.className = "top";
  top.innerHTML = `<div class="in"><h1>${escG(title)}</h1><span class="sub">${escG(sub || "")}</span><span class="sp"></span><a class="home" href="index.html">🏠 홈</a></div>`;
  const nav = document.createElement("nav"); nav.className = "gn";
  const LIST = GJ_WHO === "kim" ? GJ_NAV_KIM : GJ_NAV_NAM, titleOf = (h) => GJ_NAV_TITLE[h] || (GJ_PAGES.find(([x]) => x === h) || [h, ""])[1];
  const NAV = LIST.concat(LIST.includes(here) ? [] : [here]).map((h) => [h, titleOf(h)]).filter(([, t]) => t);
  nav.innerHTML = `<div class="in">${NAV.map(([h, t]) => `<a href="${h}" class="${h === here ? "on" : ""}">${t}</a>`).join("")}</div>`;
  document.body.prepend(nav); document.body.prepend(top);
  const f = document.createElement("footer"); f.className = "gf";
  f.innerHTML = "이 화면은 이 PC의 브라우저 안에서만 동작합니다. 체크·메모는 이 PC에 저장됩니다. 고칠 점은 화면을 캡처해서 남효주에게 알려 주세요.";
  document.body.appendChild(f);
}
/* 설정 파일(config_kim.xlsx)의 업체 목록 — 계장님 담당(내업체제외에 없는 활성 업체) */
async function gjVendors() {
  const wb = XLSX.read(await (await fetch(TOOL("config_kim.xlsx") + "?t=" + Date.now(), { cache: "no-store" })).arrayBuffer(), { type: "array" });
  const set = {}; XLSX.utils.sheet_to_json(wb.Sheets["설정"], { header: 1 }).forEach((r) => { if (r[0]) set[String(r[0]).trim()] = r[1]; });
  const no = (v) => /^(N|NO|X|0)$/i.test(String(v ?? "").trim());
  const exc = String(set["내업체제외"] || "").split(/[,;\n]/).map((x) => x.trim()).filter(Boolean);
  const all = XLSX.utils.sheet_to_json(wb.Sheets["업체"], { defval: "" }).filter((r) => String(r["업체"]).trim() && !String(r["업체"]).startsWith("※") && !no(r["활성"]));
  const mine = all.filter((r) => !exc.includes(String(r["업체"]).trim()));
  return { set, all, mine, exc, no };
}

/* 메일 작성기가 이 PC에 남긴 기록(같은 사이트라 읽을 수 있음). 한 건 = {keys:[...], vendor, subject, at, sent, who}
   keys: 출하 요청 "ship|월요일|업체", 금요일 에어 "airfri|월요일|업체", 긴급 "urgent|월요일|업체", 주문서 "po|번호", 발주 점검 "ordchk|월요일|업체" */
const HIST_KEY = "mailmaker_hist_v2";
const KIND_KO = { ship: "출하 요청", airfri: "금요일 에어", urgent: "긴급 자재", po: "주문서", ordchk: "발주 잔량 확인", internal: "사내", old: "예전 기록" };
function gjHist() { return lsG.get(HIST_KEY, []).map((r, i) => { const k = (r.keys || [""])[0], parts = k.split("|"), kind = parts[0] || "old";
  const wk = ["ship", "airfri", "urgent", "ordchk", "internal"].includes(kind) && /^\d{4}-\d{2}-\d{2}$/.test(parts[1] || "") ? parts[1] : ymdG(mondayG(new Date(r.at)));
  return { ...r, i, kind, wk, pos: (r.keys || []).filter((x) => x.startsWith("po|")).map((x) => x.slice(3)) }; }); }
function gjSetSent(i, sent) { const h = lsG.get(HIST_KEY, []); if (h[i]) { h[i].sent = sent; lsG.set(HIST_KEY, h); } }
function gjDownload(wb, name) {   // 엑셀 받기 (한글 파일 이름 유지)
  const blob = new Blob([XLSX.write(wb, { type: "array", bookType: "xlsx" })]), a = document.createElement("a");
  a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
}

/* 선박 및 에어리스트 엑셀 읽기: 선박 표(ITEM CD·MAKER·ETD 칸)와 에어 표(Purchase request 칸), 업체 = 거래처명(매칭) */
const gjHk = (v) => String(v ?? "").replace(/\s+/g, "").toUpperCase();
const gjCl = (v) => v instanceof Date ? `${p2(v.getDate())}-${["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"][v.getMonth()]}-${String(v.getFullYear()).slice(2)}` : String(v ?? "").trim();
const gjNum = (v) => { const s = String(v ?? "").replace(/,/g, ""); const m = s.match(/>>\s*([\d.]+)\s*$/); const n = Number(m ? m[1] : s); return isNaN(n) ? 0 : n; };   // "600>>2,100" → 2100
function gjHead(rows, hi) { for (let i = 0; i < Math.min(15, rows.length); i++) { const h = (rows[i] || []).map(gjHk); if (hi(h)) return i; } return -1; }
function gjParseList(wb) {
  let ship = null, air = null;
  for (const sn of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: null, raw: true });
    const hs = gjHead(rows, (h) => h.includes("ITEMCD") && h.includes("MAKER") && h.some((c) => c.startsWith("ETD")));
    if (hs >= 0 && (!ship || /선박/.test(sn))) { const h = rows[hs].map(gjHk); ship = { sn, rows: rows.slice(hs + 1), h: rows[hs].map(gjCl), c: (n) => h.indexOf(n), etd: h.map((c, i) => c.startsWith("ETD") ? i : -1).filter((i) => i >= 0), v: h.findIndex((c) => c.startsWith("거래처명")) }; }
    const ha = gjHead(rows, (h) => h.includes("ITEMCD") && h.includes("PURCHASEREQUEST"));
    if (ha >= 0 && (!air || /air/i.test(sn) && !/up/i.test(sn))) { const h = rows[ha].map(gjHk); air = { sn, rows: rows.slice(ha + 1), c: (n) => h.indexOf(n), v: h.findIndex((c) => c.startsWith("거래처명")) }; }
  }
  if (!ship && !air) throw new Error("선박·에어 표를 찾지 못했습니다");
  const S = ship ? ship.rows.filter((r) => r && gjCl(r[ship.c("ITEMCD")])).map((r) => ({ v: ship.v >= 0 ? gjCl(r[ship.v]) || "(미지정)" : "(업체 칸 없음)", fac: gjCl(r[ship.c("FAC")]), cd: gjCl(r[ship.c("ITEMCD")]), mk: gjCl(r[ship.c("MAKER")]), nm: gjCl(r[ship.c("ITEMNM")]), q: ship.etd.map((i) => gjNum(r[i])), sum: gjNum(r[ship.c("SUM")]), br: ship.c("B-R") >= 0 ? gjNum(r[ship.c("B-R")]) : null })) : [];
  const A = air ? air.rows.filter((r) => r && gjCl(r[air.c("ITEMCD")])).map((r) => ({ v: air.v >= 0 ? gjCl(r[air.v]) || "(미지정)" : "(업체 칸 없음)", fac: gjCl(r[air.c("FAC")]), cd: gjCl(r[air.c("ITEMCD")]), mk: gjCl(r[air.c("MAKER")]), nm: gjCl(r[air.c("PARTNAME")]), req: gjCl(r[air.c("PURCHASEREQUEST")]), sd: gjCl(r[air.c("SHORTDEL.")]), ne: gjCl(r[air.c("NEEDETD")]), br: air.c("B-R") >= 0 ? gjNum(r[air.c("B-R")]) : null })) : [];
  return { S, A, etd: ship ? ship.etd.map((i) => ship.h[i]) : [], shipSheet: ship && ship.sn, airSheet: air && air.sn };
}

/* 요일별 할 일 (오늘 할 일·부재 인수인계·보고에서 같이 씀). [할 일, 여는 화면 키] */
const GJ_ROUTINE = {
  1: ["출하 요청 메일 보내는 날", [
    ["남효주의 「○월 ○째주 선박 및 에어리스트의 건」 메일에서 첨부 엑셀을 저장합니다."],
    ["메일 작성기 월요일 메일에 엑셀을 끌어다 놓습니다 → 업체별 출하 요청 메일과 KET 긴급 자재 메일.", "mon"],
    ["KET 긴급 자재 메일의 붉은 칸·숫자를 한 번 보고 보냅니다."],
    ["📦 전부 받기 → .eml 더블클릭 → 보내기 → 화면 목록에서 「Outlook에서 보냈음」 체크."],
    ["오후: 남효주의 「에어 업데이트 된 전체 에어 리스트」 메일이 오면 바뀐 업체에 회신이 필요한지 봅니다(리스트 비교).", "diff"],
    ["오후: 남효주가 보내는 「선박 파렛트 수량의 건」으로 파렛트 수량을 취합합니다.", "pal"]]],
  2: ["화요일 에어 입고일", [
    ["월요일 메일에 회신이 없는 업체를 확인합니다."],
    ["에어 인보이스가 나오면 검토 메일을 보냅니다."],
    ["KET 입고·출고를 확인합니다."]]],
  3: ["정해진 메일 없는 날", [
    ["월요일 메일에 아직 회신이 없는 업체가 있으면 챙깁니다."],
    ["나온 주문서 PDF가 있으면 주문서 메일을 보냅니다.", "po"]]],
  4: ["빠진 것 챙기는 날", [
    ["나온 주문서 PDF가 있으면 주문서 메일을 보냅니다. (한국단자·연호·경신은 자동으로 빠짐)", "po"],
    ["KET 입고·출고를 확인합니다."]]],
  5: ["금요일 에어 입고 · 에어 컨펌", [
    ["에어 컨펌 도우미로 에어 컨펌을 합니다.", "air"],
    ["다음 주 할 일이 남았는지 홈에서 한 번 봅니다."]]],
};
