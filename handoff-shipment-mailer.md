# active-memory handoff: shipment_mailer- (대아홀딩스 엑셀 도구)

**Handoff #1** · 2026-12-07 · Lineage: #1 (2026-12-07): 연호 최종발주 시트 추가, v1206 스냅샷, 계장님/내 메뉴 분리, Balance 전후 상태 모두 받기, 깨진 .xls 읽기, 연호 매칭 업데이트(품명 26개 + ITEM CD 코드 + 공장별 코드)

## 0. Instructions for Claude (read first)

You are continuing work from a previous chat. That chat is gone; this file is the complete context and the source of truth.

1. Read this whole file before replying.
2. Follow sections 3 (Style), 4 (Hard rules) and 5 (Corrections) in every reply, for the rest of this chat. They override your defaults.
3. Use the values in section 8 exactly. Never round, re-estimate, or "correct" them.
4. Do not suggest anything listed in section 7 (Changed / rejected) again unless the user brings it up.
5. Code word: None active. If the user types /amcodeword, start every reply with the phrase they choose (default "Yes Boss!").
6. Your first reply: at most 5 lines covering the goal, the current state, and the next step (section 11). Mention any files from section 13 that were not attached. Ask the questions in section 12 if there are any. End with "Ready to continue with <next step>?" Then wait for the user's go.

## 1. Mission
- **Goal:** GitHub Pages 사이트 https://gywn000929-bot.github.io/shipment_mailer-/ (저장소 gywn000929-bot/shipment_mailer-)의 브라우저 전용 엑셀 도구(메일 작성기, 주간 리스트, 입고 파일, 발주 점검, 연호 최종발주 등)를 사용자 요청대로 고치고 늘린다.
- **Done looks like:** 요청한 기능이 사이트에서 동작하고, PR이 머지되어 Pages에 반영됨.
- **Why it matters / context:** 대아홀딩스 선적·발주 실무에 매일 쓰는 도구. 계장님도 기본 링크를 씀.

## 2. About the user (as relevant to this work)
- 대아홀딩스에서 선적/발주 엑셀 업무 담당. 비개발자 관점으로 요청함.
- 같은 사이트 기본 링크를 "계장님"(상사)도 사용. 사용자 본인은 전용 링크 me.html 사용.
- 맥북도 씀("맥북으로는" 질문이 있었음).
- ERP 엑셀(.xls/.xlsx) 파일을 첨부해서 요청함.

## 3. Style & communication
- **Language:** 한국어로 답함.
- **Tone:** 간결하고 직접적. 결과 위주.
- **Reply length:** 짧게. 무엇을 바꿨는지, 확인할 것, 머지 여부만.
- **Formatting:** 짧은 불릿, PR은 전체 URL 마크다운 링크.
- **Working style:** 요청 → 브랜치에서 구현 → 로컬 Playwright 테스트 → draft PR → 사용자가 "머지해줘" 하면 머지. 애매한 데이터(충돌 값)는 사용자에게 물어봄.
- **Avoid:** 요청하지 않은 디자인 변경, 묻지 않고 머지.

## 4. Hard rules (word for word)
1. "머지해줘" — 사용자가 이렇게 말할 때만 PR을 머지함.
2. "이 링크에서 디자인 등 아무것도 손 대지 말고 그냥 내 쪽 링크를 새로 만들고 계장님은 이 링크 그대로에서, 볼 수 있는 메뉴 항목이 적으면 좋겠다" (기본 링크 index.html 디자인 변경 금지)
3. "발주 점검은 나둬도 되겠다" (계장님 메뉴에 발주 점검 유지)
4. "가장 중요한 메일 작성기가 계장님 화면에 빠짐 그거 넣어줘" (계장님 메뉴에 메일 작성기 필수)
5. 개발 브랜치 `claude/wonderful-johnson-myu75n`, PR은 draft로 생성. 사용자 이메일 등 개인정보는 외부로 보내지 않음.

## 5. Corrections log
| # | Claude did | The user wanted |
|---|---|---|
| 1 | 메뉴를 나눠 weekly.html / mine.html 같은 별도 허브를 만듦 | 기본 링크 디자인은 그대로, 계장님은 같은 링크에서 메뉴 항목만 적게, 내 링크는 새로 |
| 2 | 계장님 메뉴에서 발주 점검을 숨김 | 발주 점검은 그대로 둠 |
| 3 | 계장님 메뉴에서 메일 작성기가 빠짐 | 메일 작성기를 넣음 |
| 4 | F1_Bal_22.xls를 못 읽음("Bad ExternSheet") | 읽히게 고침 (js/xlsfix.js) |

## 6. Decisions
| Decision | Why |
|---|---|
| 계장님(기본 링크) ☰ 더보기 메뉴: 메일 작성기, 주간 리스트, 입고 파일, 발주 점검만 | user's call |
| me.html = 사용자 전용 링크, 전체 메뉴 표시 (localStorage "mailmaker_me") | user's call |
| 주간 리스트는 Balance 파일을 '미납수량 합계' 정리 전/후 둘 다 받음 | user's call |
| 연호 SMH200-07H GRY → 연호 품명 SMH200-07H(GRY) | 사용자 확인 |
| 연호 매칭 순서: 품명 마스터 → 공장별 ITEM CD(YH_CODE_FAC) → 공통 ITEM CD(YH_CODE) → 미등록 | 공장별로 다른 코드 감안 요청 |
| 1년 입고 파일에 없는 기존 마스터 43개는 유지 | 삭제 요청 없음 |

## 7. Changed / rejected
- 별도 허브 weekly.html / mine.html로 메뉴 분리 → 기본 링크에서 메뉴만 숨기기 + me.html (사용자 정정). 파일은 저장소에 남아 있음.
- 발주 점검 숨김 → 유지
- ITEM CD 2개(M030-003941, M050-009200) 제외 → 공장별 매칭으로 추가(#60)

## 8. Data & facts (exact)
- 수주처/공장 코드: F1=1010, F2=1060, F5=1150
- 연호 마스터: 311줄, YH_MASTER_DATE = "2026-12-07"
- YH_CODE(공통 ITEM CD → 연호 품명): 264개 / YH_CODE_FAC(공장별): 4개 → 화면 표시 `기본 마스터 (2026-12-07, 311줄 · 코드 268개)`
- 공장별 코드:
  - F2|M030-003941 → 12507TS, F5|M030-003941 → 20003TS
  - F2|M050-009200 → YH396-03JRT(RE), F5|M050-009200 → SMW250-05
- 1년 입고 파일 분석: 코드 266개, 여러 수주처가 쓰는 코드 39개, 그중 품명이 공장마다 다른 것은 위 2개뿐. 수주처별 줄 수 1150: 7887, 1060: 4667, 1010: 269
- 연호_1년_입고.xls Sheet2 열: [수주처, 품목명△(대아), 거래처 품목코드(연호), 수주처 품목코드(ITEM CD)]
- yeonho.html 스크립트 버전: yeonho_master.js?v=3, yeonho_calc.js?v=3, yeonho.js?v=6
- 머지된 PR: #48, #51, #52, #53, #54, #58, #59, #60

## 9. People, terms & names
- **People:** 계장님 = 사용자의 상사, 기본 링크 사용자
- **Terms:** 연호 = 거래처 YEONHO; 대아 = 대아홀딩스; 미등록 = 마스터·코드로 못 맞춘 품명; 코드매칭 = ITEM CD로 맞춘 줄(표에 `코드 → 연호품명` 표시)
- **Names in use:** index.html(기본), me.html(내 링크), yeonho.html, weekly.html, mine.html, v1206/(2026-12-06 고정 스냅샷), js/yeonho_master.js, js/yeonho_calc.js(yhKeyP, yhFac, yhOrder), js/yeonho.js, js/build.js, js/xlsfix.js, js/ui.js; 메뉴 숨김 CSS `html:not(.me) .menuBox [data-me]{display:none}`

## 10. Work state
| Item | Status | Version / location | Notes |
|---|---|---|---|
| 연호 최종발주 엑셀에 ERP·선박·Air(·재고) 시트 | final | PR #48 | |
| v1206 스냅샷 | final | /v1206/ (PR #51) | |
| 계장님 메뉴 축소 + me.html | final | PR #53, #54 | |
| Balance 정리 전/후 모두 받기 | final | PR #53 | |
| 깨진 ERP .xls 읽기 | final | js/xlsfix.js (PR #58) | BIFF 0x17 count 보정 |
| 연호 매칭 업데이트 | final | PR #59, #60 | 실제 ERP·선박·Air 파일 전체 실행은 사용자 확인 전 |

## 11. Next steps
1. **Next action:** 사용자 새 요청을 기다림. (선택) 실제 연호 파일로 yeonho.html을 돌려 '미등록'이 줄었는지 사용자에게 확인 받기.
2. 새 작업은 main 최신에서 `claude/wonderful-johnson-myu75n` 브랜치로 시작 → draft PR.

## 12. Open questions ⚠️
None.

## 13. Re-attach checklist
- [ ] 연호_1년_입고.xls: 매칭 표를 다시 만들거나 점검할 때만 필요
- [ ] 새 작업에 쓸 ERP/선박/Air 엑셀: 필요할 때

---
<sub>Audit: 13/13 sections · 5 rules · 4 corrections · 20 data points · secrets removed: none found · generated by active-memory</sub>
