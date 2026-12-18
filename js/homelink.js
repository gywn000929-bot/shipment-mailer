/* 모든 도구 화면 위쪽 머리줄에 「🏠 홈」 버튼 (홈 = gj/index.html, 남효주·계장님 같이 씀).
   주소에 ?who=kim|nam 이 있으면 그대로 넘긴다. 이미 홈으로 가는 링크가 있거나 머리줄(header)이 없으면 아무것도 안 한다. */
"use strict";
(function () {
  function add() {
    const h = document.querySelector("header"); if (!h || h.querySelector('a[href*="gj/index.html"], .homeLink')) return;
    const who = new URLSearchParams(location.search).get("who");
    const a = document.createElement("a");
    a.className = "btn sm homeLink"; a.textContent = "🏠 홈"; a.title = "홈(오늘 할 일·하는 일 버튼)으로 갑니다";
    a.href = "gj/index.html" + (who ? "?who=" + encodeURIComponent(who) : "");
    const sp = h.querySelector(".sp");
    if (sp) { sp.after(a); return; }
    // 버튼 모양이 없는 머리줄(제목 + 설명만): 흰 단추로 보이게
    a.style.cssText = "display:inline-block;margin-top:8px;padding:5px 12px;border-radius:8px;background:#fff;color:#1e3a5f;font-weight:700;font-size:14px;text-decoration:none;border:1px solid #cbd5e1";
    h.appendChild(a);
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", add); else add();
})();
