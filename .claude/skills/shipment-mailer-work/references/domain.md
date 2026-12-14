# 업무 지식과 파일 지도

## 사람과 링크

| 누구 | 링크 | 설정 파일 | 메뉴 |
|---|---|---|---|
| 김민지 계장님 | 기본 링크 `index.html` (`?who=kim`이면 계장님 설정 자동 선택) | `config_kim.xlsx` | 전체 메뉴 (2026-12-14부터 기본) |
| 남효주 (사용자) | `me.html` 또는 `?me=1` (localStorage `mailmaker_me`) | `config.xlsx` | 전체 메뉴 |

- 2026-12-14 요청으로 ☰ 더보기 전체 메뉴(`data-me` 항목 포함)를 기본 링크에서도 모두에게 보인다.
  `?me=0`으로 연 PC만 짧은 메뉴(`html:not(.me) .menuBox [data-me]{display:none}`)로 돌아간다.
- `gj/`는 계장님 전용 화면 모음(오늘 할 일, 회신 추적, 주간 보고, 부재 인수인계 등)이다.

## 업무 용어

| 용어 | 뜻 |
|---|---|
| 대아 | 대아홀딩스 (우리 회사) |
| F1 / F2 / F5 | 공장. 수주처 코드 F1=1010, F2=1060, F5=1150 |
| 선박리스트 / 에어리스트 | 주간 출하 요청 대상. 선박은 ETD 열별 수량, 에어는 Purchase request |
| ETD | 선적 예정일. 첫 ETD 열 = "이번 주"(노란색 강조) |
| 화요일 에어 | 월요일 주간 리스트(선박 표 있는 파일)의 에어. KET와 `장납` 시트 품목은 전부, 나머지는 NEED ETD가 URGENT인 것만 |
| 금요일 에어 (REMAIN) | 수요일 REMAIN 리스트. Remain = Purchase request − 출고수량. 입고 요망일은 그 주 금요일, 제목 끝 `(금요일 에어)` |
| BALANCE / STOCK | 미납·재고 시트(`F1 Bal`, `F2 JST Bal`, `F2 Sto` 등). BALANCE 1 = BALANCE + STOCK, B-R = BALANCE 1 − SUM |
| 연호 (YEONHO) | 거래처. 품명이 대아와 달라 매칭 표가 필요함 |
| 연호 매칭 순서 | 품명 마스터 → 공장별 ITEM CD(`YH_CODE_FAC`) → 공통 ITEM CD(`YH_CODE`) → 미등록 |
| 미등록 | 마스터·코드로 못 맞춘 품명 |
| KET / JST / DONG-A | MAKER. 같은 MAKER를 여러 업체가 나눠 씀(KET → 한국단자공업/태양단자 등). `js/vendor_table.js` 거래처 표로 구분 |
| 장납 | 에어 장기 납품 시트 |
| 주문서(PO) | ERP에서 뽑은 발주서 PDF. 여러 업체·여러 PO가 한 파일에 있음 |
| 주차 | 기준 주 월요일 + 3일(목요일)이 속한 달과 `ceil(일/7)`. 예: 11/30 주 → 12월 1주 |

## 메일 문구 규칙

- 남효주 이름 메일은 "안녕하세요. 대아홀딩스 남효주 입니다."로 시작한다.
- 본문에 호칭(과장님, 계장님 등)을 넣지 않는다. 메일 `수신:` 줄도 넣지 않는다.
- 업체 메모는 화면에만 보이고 메일 본문에는 넣지 않는다.
- 계장님 메일 양식은 `config_kim.xlsx` 설정 시트를 따른다.
- 메일은 초안(.eml, Outlook 임시 보관함)까지만 만들고 보내지 않는다.
- 중복 발송 방지 기록 키: 주문서 `po|번호`, 출하 요청 업체+기준 주, 금요일 에어 `airfri|기준 주|업체`.

## 화면별 파일 지도

| 화면 | HTML | 주요 스크립트 | 하는 일 |
|---|---|---|---|
| 메일 작성기 | `index.html` | `run.js`, `mail.js`, `mailtext.js`, `lists.js`, `config.js` | 선박·에어 리스트 → 업체별 출하 요청 메일, 주문서 PDF → 업체별 주문서 메일 |
| 주간 리스트 만들기 | `list.html` | `build.js` | 공장별 요청 파일 → `선박 및 에어리스트` 엑셀 (엑셀 매크로 `선박리스트_만들기`와 같은 규칙) |
| 입고 파일 만들기 | `inbound.html` | `inbound.js` | 업체 회신 엑셀 → 전산 업로드용 입고 엑셀, 회신 추적(`gj/replies.html`) 자동 기록 |
| 발주 점검 | `balju.html` → `index.html?solo=ord`로 이동 | `order.js` | 발주 점검, ERP 미납 공장·납기월별 합계 |
| 출고 점검 | `chulgo.html` | `chulgo.js` | 에어·긴급 품목 출고일자, 입고·출고 수량 대조, 에어 컨펌 대조, 엑셀·Word 보고서 |
| 수주 등록 확인 | `check.html` | `check.js` | 태국 주문서 원본 ↔ 전산 수주현황 줄별 대조, Outlook 받은 편지함 주문서 첨부 확인 |
| 연호 발주·점검 | `yeonho.html` | `yeonho.js`, `yeonho_calc.js`, `yeonho_master.js` | 연호 미납조회 + 주간 리스트 → 최종발주·입고 점검 (매크로 `연호_발주_재고포함`, `연호_입고점검`) |
| KET 대기건·파렛트 | `ket.html` | `ket.js` | 품목별 대기 수량과 파렛트 배정 |
| 파렛트 수량 취합 | `pallet.html` | `pallet.js` | 주간 파렛트 갯수 양식, 계장님께 보내는 수량 메일 |
| 업체 미납 대사 | `match.html` | `match.js` | 전산 미납 ↔ 업체 잔량 표 대조 |
| 작은 도구 | `tools.html` | `tools.js` | USD 출고단가 계산, 픽업 요청 메일, 미결 트래커 |
| 리스트 공유 메일 (예전 이름 "계장님께 메일") | `gyejang.html` → `index.html`의 해당 화면으로 이동 | — | 계장님께 보내는 메일 |
| 공통 | — | `core.js`, `ui.js`, `xlsfix.js`, `internal.js` | 공통 함수, 화면 부품, 깨진 ERP .xls 읽기 보정 |

## ERP 파일을 읽을 때 자주 걸리는 것

- 일부 ERP `.xls`는 EXTERNSHEET 개수 기록이 규격과 달라 "Bad ExternSheet"로 못 읽는다.
  `js/xlsfix.js`(수주 등록 확인은 `ckFixXls`)로 보정한다. 새 화면에서 ERP .xls를 읽으면 이 보정을 거친다.
- 같은 뜻의 머리글이 파일마다 다르다(`수주순번`/`순번△`, `단위`/`수주단위`, `Item cd`/`ITEM CD`).
  대소문자·공백을 무시하고, 아는 별칭을 모두 받는다.
- Fac 열이 없는 파일은 파일 이름(`…_F1.xlsx`, `F5_VSE_LIST…`)이나 시트 이름에서 공장을 찾는다.
- 숫자 칸에 `600>>2,100` 같은 값이 오면 뒤 숫자를 쓰고, `500>>0`은 제외한다(에어 리포트).
- 정렬은 FAC → MAKER → 품목명(하이픈 무시, 엑셀과 같게).
- 주문서 PDF는 ERP에서 바로 저장한 것만 읽힌다(스캔 이미지는 글자를 못 읽음).

## 브라우저 저장소(localStorage) 키

PC·브라우저마다 따로 저장된다. 키 이름을 바꾸면 계장님이 쌓아 둔 기록이 사라지므로 바꾸지 않는다.

`mailmaker_me`, `gj_replies_v1`, `ket_pallet_v1`, `match_alias_v1`, `ck_item_map_v1`
