# -*- coding: utf-8 -*-
"""
업체 마스터 한 곳에서 두 설정 파일을 만든다.
  config.xlsx        : 남효주 기준 (출하 요청 메일 + 주문서)
  config_kim.xlsx : 김민지 계장 기준 (주문서 전 업체 + 출하 요청)
업체 시트는 둘 다 같고, 설정 시트(이름/서명/제목형식/본문)만 다르다.
실행: python make_config.py --force

주의: 브라우저 화면의 "업체·설정 고치기"로 고쳐서 GitHub에 올린 config*.xlsx 가 있으면 그 파일이 기준이다.
      이 스크립트로 다시 만들면 그 수정이 사라지므로, 엑셀과 VENDORS 가 다르면 멈춘다.
      (엑셀 쪽 수정을 버리고 다시 만들려면 --discard-web-edits 를 함께 준다. 보통은 엑셀 내용을 VENDORS 에 먼저 옮긴다.)
"""
import os, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
HDR = ["업체", "받는사람", "추가참조", "수신줄", "호칭", "MAKER", "엑셀첨부", "메모", "활성", "거래처명(주문서)", "발주서발송", "주문서약칭", "주문서추가문구", "출하요청발송", "업체코드"]

# 업체, 받는사람, 추가참조, 수신줄, 호칭, MAKER, 엑셀첨부, 메모, 활성, 거래처명(주문서), 발주서발송, 주문서약칭, 주문서추가문구, 출하요청발송, 업체코드
VENDORS = [
 # 기준: '업체별 담당자 E-Mail 주소(주문서 송부)' 정리본의 업체명. 예전 이름은 거래처명(주문서) 칸에 별칭으로 남김.
 ["대일CST", "skim@daeilcst.co.kr", "", "", "계장님", "DAEIL CST", "Y", "", "Y", "대일CST, 대일", "Y", "대일CST", "", "Y", "2090"],
 ["김해반도", "sclee@bandoamp.com, kjkim@bandoamp.com", "", "", "", "AMP, TE", "Y", "", "Y", "반도기전 김해, 반도기전(김해), 반도기전 김해지점, 김해반도", "Y", "반도김해", "", "Y", "2150"],
 ["진영반도", "sales4@bandomk.com, sales1@bandomk.com", "jongho.lee@bandomk.com", "", "선임님", "MOLEX", "Y", "", "Y", "반도기전, 반도기전 진영, 진영반도", "Y", "반도진영", "", "Y", "2140"],
 ["멕텍(MEC)", "smlee@mec.co.kr, yuk7400@mec.co.kr", "", "", "차장님", "MEC", "N", "", "Y", "엠이시시스텍, MEC, 멕텍(MEC), 멕텍", "Y", "MEC", "", "Y", "3820"],
 ["위성단자", "wesung-1989@daum.net", "", "", "과장님", "CAIS ELECTRONICS, JIN, WESUNG, JEONO", "N", "", "Y", "위성단자", "Y", "위성", "", "Y", "2330"],
 ["정우 RTI", "jungwoo4050@hanmail.net", "", "", "대표님", "JUNGWOO", "N", "", "Y", "정우 RTI, 정우", "N", "정우", "", "Y", "4060"],
 ["태양기전", "kyc8391@hanmail.net, hanyang78@hanmail.net, hoongidance@gmail.com", "", "", "", "DAEMYUNG, DUCKSUNG, TAEYOUNG, TAEYANG, DONG-A, DONG-A BESTECH, BAEG SAN, KDK, UNICAM", "Y", "", "Y", "태양기전", "Y", "태양기전", "", "Y", "4350"],
 ["태양단자", "kwak@tae-yang.co.kr", "", "", "대리님", "KET", "N", "KET 품목 중 태양단자 경유분. 품목지정 시트로 나눌 수 있음", "Y", "태양단자", "Y", "태양단자", "", "Y", "2451"],
 ["성우실업", "swcfuse@thermalcutoff.com", "", "", "과장님", "SUNG WOO", "N", "", "Y", "성우실업, 성우", "Y", "성우", "", "Y", "3470"],
 ["연호엠에스", "yh0511@yeonho.com", "", "", "", "YEONHO", "N", "주문서·출하 요청 메일 모두 안 보냄", "Y", "연호전자, 연호, 연호엠에스", "N", "연호", "", "N", "3840"],
 ["보성실리텍", "sales@bosungsilitech.co.kr", "", "수신: 김진수 이사님", "이사님", "BOSUNG", "N", "", "Y", "보성실리텍, 보성", "Y", "보성", "", "Y", "2170"],
 ["삼풍전선공업", "", "", "", "", "SAMPOONG", "N", "주문서 메일 안 보냄. 출하 요청용 메일 주소 없음", "Y", "삼풍, 삼풍전선공업", "N", "삼풍", "", "Y", "2680"],
 ["번영하이테크", "by_hitech@naver.com", "", "수신: 이미경 실장님", "실장님", "BUNYOUNG", "N", "", "Y", "번영하이테크, 번영", "Y", "번영", "", "Y", "5440"],
 ["대아산업", "sale@daeatube.com, songdh40@daeatube.com", "", "수신: 송대호 과장님, 조정화 대리님", "대리님", "DAE-A INDUSTRIAL", "N", "출하 요청 메일에 주문서(PDF) 첨부 필요", "Y", "대아산업", "Y", "대아산업", "", "Y", "4120"],
 ["뉴콘", "k8048k@naver.com", "", "", "", "", "N", "", "Y", "뉴콘", "Y", "뉴콘", "", "Y", "3480"],
 ["대성테크", "daesung3570@naver.com", "", "", "대표님", "DAESUNG TECH", "N", "최석주 대표 (계장님 메일 기준)", "Y", "대성테크", "Y", "대성테크", "", "Y", "5330"],
 ["KET", "kkh@ket.com", "hkko@ket.com, ksj95@ket.com, kim.js@ket.com, grace@ket.com, nsc@ket.com, ketsale@ket.com, tskim@ket.com", "", "", "KET", "N", "주문서 메일 안 보냄 (주간 긴급 자재 메일은 별도)", "Y", "한국단자공업, 한국단자, KET", "N", "KET", "", "Y", "2465"],
 ["BIT 이엔엠", "gb0831@nate.com, aaa0802@nate.com", "", "", "대리님", "BIT, LS CABLE", "N", "", "Y", "비아이티 이앤엠, 비아이티, BIT, 비아이티이엔엠, BITENM, BIT 이엔엠", "Y", "BIT", "", "Y", "3650"],
 ["경신", "hdlee@kyungshin.co.kr, hksong@kyungshin.co.kr", "", "", "매니저님", "KYUNG SHIN", "N", "주문서 메일 안 보냄(엑셀 발주서 별도). 이헌동 선임매니저·송현경 매니저", "Y", "경신전선, 경신", "N", "경신", "", "Y", "3700"],
 ["필룩스", "vtrboy@feelux.com", "rhkdqja2801@feelux.com, gotn@feelux.com, ryu80@feelux.com", "", "부장님", "FEELUX", "N", "", "Y", "필룩스, KH필룩스, 케이에이치필룩스", "Y", "필룩스", "", "Y", "2410"],
 ["TSE", "tse2023@naver.com", "", "", "대표님", "TSE", "N", "", "Y", "티에스이, TSE, 태성일렉트론", "Y", "TSE", "", "Y", "5270"],
 ["한림전자", "hanlimsale@daum.net", "", "", "", "HANLIM", "N", "", "Y", "한림전자, 한림", "Y", "한림", "", "Y", "2500"],
 ["JST", "theconn@theconnintl.co.kr", "", "수신: 유진서 주임님", "주임님", "JST", "N", "주문서는 더콘으로만 보냄", "Y", "JST, 한국제이에스티", "N", "JST", "", "Y", "2490"],
 ["SL", "", "", "", "", "SL", "N", "주문서 메일 안 보냄. 출하 요청용 메일 주소 없음", "Y", "SL, 에스엘, 에스엘전자", "N", "SL", "", "Y", "2240"],
 ["더콘", "theconn@theconnintl.co.kr", "", "수신: 유진서 주임님", "주임님", "", "N", "AMPHENOL 품목은 텔콤 업체로 분리함", "Y", "더콘, 더콘INTL, 더콘아이엔티엘", "Y", "더콘", "", "Y", "4360"],
 ["텔콤씨앤에스", "cslim@telcom.kr", "chlee@telcom.kr, seunghwan.lee@telcom.kr, kslee@telcom.kr", "", "", "AMPHENOL", "N", "임충신 담당(미납잔량 메일 기준). 더콘과 같은 회사인지 확인 필요", "Y", "텔콤, 텔콤씨앤에스", "Y", "텔콤", "", "Y", "4690"],
 ["태진아이엔티", "taejin@taejin2.com", "", "", "", "TAEJIN", "N", "", "Y", "태진아이엔티, 태진, 태진코아", "Y", "태진", "", "Y", "4400"],
 ["삼화전자공업", "cbc2728@samwha.com, hms@samwha.com", "", "", "", "SAMWHA", "N", "", "Y", "삼화전자공업, 삼화", "Y", "삼화", "", "Y", "4190"],
 ["런너테크", "runnertec@runnertec.com", "", "수신: 최성호 팀장님", "팀장님", "HAENGSUNG", "N", "런너테크 경유 (행성사 리드타임 5~6주)", "Y", "행성사, 런너테크", "Y", "행성사", "", "Y", "5420"],
 ["이테크전자", "etech67@korea.com", "", "", "", "ETECH, E-TECH", "N", "", "Y", "이테크전자, 이테크", "Y", "이테크", "", "Y", "2370"],
 ["기성전선", "ygje@kiseong.co.kr", "", "", "", "KISEONG", "N", "", "Y", "기성전선, 기성", "Y", "기성", "", "Y", ""],
 ["명보케이블", "pkk@mbcable.co.kr, kch@mbcable.co.kr", "", "", "", "MYUNGBO", "N", "", "Y", "명보케이블, 명보", "Y", "명보", "", "Y", ""],
 ["NHT", "jhl@nhtco.kr", "kmh4728@nht.co.kr, lucia@nhtco.kr", "", "", "NHT", "N", "담당자 변경(2026.10~ 이지현)", "Y", "엔에이치티, 뉴한테크, NHT", "Y", "NHT", "", "Y", "3730"],
 ["부천공업", "", "", "", "", "BUCHEON", "N", "주문서 메일 안 보냄. 출하 요청용 메일 주소 없음", "Y", "부천공업, 부천", "N", "부천", "", "Y", "4650"],
 ["에코로아", "ecoroa05@ecoroakorea.com", "", "", "책임님", "ECOROA, UJU", "N", "", "Y", "에코로아, 주식회사 에코로아 (UJU)", "Y", "에코로아", "", "Y", "4840"],
 ["상아 TRADING", "ls9783@naver.com", "", "", "", "LITTEL FUSE", "N", "", "Y", "상아 TRADING, 상아트레이딩, 상아", "Y", "상아", "", "Y", "4580"],
 ["세일테크", "seilcom3@hanmail.net", "", "", "", "SEIL, SAEIL, DAEDUK, DAEYOUNG CABLE", "N", "", "Y", "세일테크, 세일, 세일산업", "Y", "세일", "해당 납기일에 입고 부탁드립니다.", "Y", "3540"],
 ["하이테크전자부품", "jhg@ihitech.co.kr, lgy@ihitech.co.kr", "", "", "계장님", "HITECH, HIROSE", "N", "", "Y", "하이테크전자부품, 하이테크", "Y", "하이테크", "", "Y", "2460"],
 ["아스리엘전자", "eunbi0312@naver.com", "", "", "", "ASIREL, JAM", "N", "", "Y", "ASIREL, 아스리엘전자, ASRIEL ELECTRON, ASRIEL", "Y", "ASIREL", "", "Y", "4270"],
 ["엠이", "", "", "", "", "", "N", "엠이시시스텍과 다른 업체인지 확인 필요", "N", "엠이", "Y", "엠이", "", "Y", "4730"],
 ["러버원", "rubberone@naver.com", "", "", "", "RUBBERONE", "N", "", "Y", "러버원", "Y", "러버원", "", "Y", "5290"],
 ["선진에스티", "sunjinkch@naver.com", "sunjinst01@naver.com, ypjoo@sunjinst.co.kr", "", "", "KYOCERA", "N", "", "Y", "선진에스티", "Y", "선진", "", "Y", "5300"],
 ["성진종합상사", "sjw7334@hanmail.net", "", "", "", "SUNGJIN", "N", "", "Y", "성진종합상사", "Y", "성진", "", "Y", "3210"],
 ["승일테크", "hhh3a@hanmail.net", "", "", "", "AFC", "N", "", "Y", "승일테크", "Y", "승일", "", "Y", "5400"],
 ["씨디에이", "cdakmj@cda-korea.com", "cdajjw@cda-korea.com, cdaerc@cda-korea.com", "", "", "YAZAKI", "N", "", "Y", "씨디에이", "Y", "씨디에이", "", "Y", "4590"],
 ["에스엠이코리아", "smekr@smekorea.co.kr", "", "", "", "SME, CHEMTROS", "N", "", "Y", "에스엠이코리아", "Y", "에스엠이", "", "Y", "4030"],
 ["조은전자", "joeun@joeunelectro.co.kr", "", "", "", "", "N", "", "Y", "조은전자", "Y", "조은", "", "Y", "4860"],
 ["피엘상사", "qkrwlg123@naver.com", "", "", "", "", "N", "", "Y", "피엘상사", "Y", "피엘", "", "Y", "4100"],
 ["고려엔티씨", "", "", "", "", "KORYO NTC", "N", "주문서 메일 안 보냄. 출하 요청용 메일 주소 없음", "Y", "고려엔티씨", "N", "고려엔티씨", "", "Y", "5240"],
 ["동성폴리머", "", "", "", "", "KUMHO POLYCHEM", "N", "주문서 메일 안 보냄. 출하 요청용 메일 주소 없음", "Y", "동성폴리머", "N", "동성폴리머", "", "Y", ""],
 ["YC TRADE", "", "", "", "", "", "N", "주문서 메일 안 보냄. 출하 요청용 메일 주소 없음", "Y", "YC TRADE, YC TRADE(HONGKONG)CO. LIMITED, YC TRADE HONGKONG", "N", "YC TRADE", "", "Y", "4920"],
]

NOTES = [
 "※ MAKER: 선박/에어리스트의 MAKER 칸 값(쉼표로 여러 개). 비어 있으면 그 업체 품목은 '미지정'으로 나옴. 받는사람/참조도 쉼표 구분.",
 "※ 엑셀첨부=Y: 출하 요청 메일에 선박 표 대신 엑셀 첨부. 메모: 출하 요청 본문 맨 위 빨간 글씨(보내기 전 삭제). 활성=N: 무시.",
 "※ 거래처명(주문서): 주문서 PDF 거래처명 칸의 이름(쉼표로 여러 개). 발주서발송=N: 주문서 메일 안 만듦. 주문서약칭: 제목/첨부 파일명. 주문서추가문구: 본문 '감사합니다' 앞 한 줄.",
 "※ 출하요청발송=N: 선박/에어리스트에 품목이 있어도 출하 요청 메일을 만들지 않음(조용히 건너뜀).",
 "※ 업체코드: 전산 업체코드. 입고 파일(전산 올리는 엑셀)의 네 번째 칸에 들어감.",
 "※ 선박리스트에 '업체' 열이 있으면 MAKER보다 그 값을 먼저 씀. 값은 이 시트의 '업체' 이름과 같아야 함.",
]


def build(path, settings_rows, overrides_rows, strip_greeting=False):
    wb = Workbook(); ws = wb.active; ws.title = "업체"
    ws.append(HDR)
    for r in VENDORS:
        r = list(r)
        r[4] = ""               # 호칭(과장님·선임님 …)은 쓰지 않음: 메일은 "안녕하세요."로 시작
        if strip_greeting:      # 계장님 메일은 '수신: ○○○' 줄도 쓰지 않음 (기존 메일 기준)
            r[3] = ""
        ws.append(r)
    ws.append([])
    for n in NOTES:
        ws.append([n])
    ws2 = wb.create_sheet("품목지정"); ws2.append(["ITEM CD", "업체", "비고"])
    for r in overrides_rows:
        ws2.append(r)
    ws3 = wb.create_sheet("설정"); ws3.append(["항목", "값", "설명"])
    for r in settings_rows:
        ws3.append(r)
    for w in (ws, ws2, ws3):
        for c in w[1]:
            c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="DDEBF7")
        for col_cells in w.columns:
            width = max(len(str(c.value).split("\n")[0]) if c.value else 0 for c in col_cells)
            w.column_dimensions[col_cells[0].column_letter].width = min(max(10, width * 1.4 + 2), 70)
    for row in ws3.iter_rows(min_row=2, min_col=2, max_col=2):
        for c in row:
            if c.value and "\n" in str(c.value):
                c.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(path); print("생성:", path)


COMMON = [
 ["제목형식", "대아홀딩스 {월}월 {주}째주 출하 요청의 건", "출하 요청 메일 제목. {월}, {주}가 숫자로 바뀜"],
 ["에어만제목접미", "(에어)", "선박 없이 에어만 있을 때 제목 끝"],
 ["ETD열개수", "2", "메일에 넣을 ETD 열 개수. --etd 옵션으로 덮어쓸 수 있음"],
 ["공장코드", "F1=1010, F2=1060, F5=1150", "입고 파일(전산 올리는 엑셀)에서 Fac 대신 쓰는 수주처 코드"],
 ["수량없는행포함", "Y", "Y: 업체 전체 품목(수량 0 포함)을 표/첨부에 넣음(기존 메일 방식). N: 이번 주 수량 있는 행만"],
 ["선박제목줄", "선박리스트 (노란색 수량, {입고일} 입고 요망)", "선박 표 위 제목 줄. {입고일} 자리에 굵은 날짜. 비우면 줄을 넣지 않음"],
 ["선박첨부안내", "첨부 선박 리스트는 자재 입고 전 입고수량 기재하여 회신 부탁드립니다.", "엑셀 첨부 업체의 선박 안내 문구(표 대신)"],
 ["에어제목줄", "에어리스트 (노란색 수량, {입고일} 입고 요망)", "에어 표 위 제목 줄(월요일·금요일 메일 공통). {입고일} 자리에 굵은 날짜"],
 ["본문글꼴", "맑은 고딕", "메일 본문·표 글꼴: 맑은 고딕, 굴림, 돋움, 바탕, 궁서, Arial, Calibri, Tahoma 중 하나"],
 ["화요일에어전체업체", "KET", "화요일 에어(월요일 리스트)에서 NEED ETD와 상관없이 전부 요청하는 업체(업체 이름 또는 MAKER, 쉼표로 구분). '에어 장납' 시트 품목도 전부, 나머지는 URGENT만"],
 ["금요에어제목접미", "(금요일 에어)", "수요일 REMAIN 리스트로 만드는 금요일 에어 메일 제목 끝"],
 ["출하요청본문", '{인사}\n{안내}\n\n{선박}\n\n{에어}\n\n감사합니다.', '출하 요청 메일 본문(월요일 주간 리스트). {인사}=호칭+출하요청인사+발신자소개, {안내}=첨부/하기 내용으로 금주 선박 리스트 송부 드립니다, {선박}=선박 제목줄+표(또는 첨부 안내), {에어}=에어 제목줄+표. {선박}/{에어}는 한 줄에 그것만 적기'],
 ["금요에어본문", '{인사}\n하기 내용으로 금주 금요일 에어 리스트 송부 드립니다.\n\n{에어}\n\n감사합니다.', '금요일 에어 메일 본문(수요일 REMAIN). {인사}, {에어}는 출하요청본문과 같음'],
]

# 월요일 출하 요청: 에어리스트를 선박리스트 위에 (사용자 요청, 남효주·계장님 모두)
NAM_SHIP = '{인사}\n{안내}\n\n{에어}\n\n{선박}\n\n감사합니다.'
NAM = [
 ["공통참조", "ejkim@kdaea.com, minji3907@kdaea.com", "모든 메일에 들어가는 참조 (황경진 퇴사로 제외)"],
 ["발신자소개", "대아홀딩스 남효주 입니다.", "출하 요청 메일 인사 뒤에 붙는 문구"],
 ["출하요청인사", "안녕하세요.", "출하 요청 메일 첫 줄 인사. 뒤에 발신자소개가 붙음"],
 ["내업체", "김해반도, 대아산업, 대일CST, 번영하이테크, 성우실업, 연호엠에스, 위성단자, 진영반도, 태양기전, 태양단자, 필룩스", "'내 업체만'을 켰을 때 출하 요청 메일을 만들 업체(쉼표로 구분)"],
 *[[r[0], NAM_SHIP, r[2]] if r[0] == "출하요청본문" else r for r in COMMON],
 ["주문서제목형식", "대아 주문서-{PO}", "주문서 메일 제목"],
 ["주문서첨부이름", "{PO}.pdf", "첨부 PDF 파일명"],
 ["주문서본문", "{호칭}안녕하세요. 대아홀딩스 남효주 입니다.\n수고 많으십니다.\n\n상기 제목에 따라 주문서 송부하오니\n첨부파일 확인 및 수신 여부 회신 부탁드리겠습니다.\n\n{추가문구}\n\n감사합니다.",
  "주문서 메일 본문(줄바꿈 Alt+Enter). {호칭}=업체 시트 호칭, {추가문구}=업체 시트 주문서추가문구(없으면 그 줄 삭제)"],
 ["내부받는사람", "minji3907@kdaea.com", "📨 리스트 공유 메일의 받는 사람. 비우면 그 메뉴가 숨겨짐"],
 ["내부참조", "ejkim@kdaea.com", "📨 리스트 공유 메일의 참조"],
 ["내부제목형식", "{월}월 {주}째주 선박 및 에어리스트의 건", "📨 리스트 공유 메일 제목(에어 업데이트·REMAIN은 앞에 Re: 가 붙음)"],
 ["서명", "--------------------------------------------------------------------\nD.E.TECH / DAE-A HOLDINGS CO.,LTD\nNAM HYO JU (南孝周)\nTEL: 070-4272-6682\nFAX: 055-296-1679\nMOBILE: 010-8696-0243\nMAIL: hjnam@kdaea.com\n--------------------------------------------------------------------\n12, Chasang-ro 30 beon-gil, Uichang-gu, Changwon-si, Gyeongsangnam-do, Korea\n--------------------------------------------------------------------", "Outlook 기본 서명이 없을 때만 사용"],
]

# 계장님 금요일 에어: 표 아래 "미대응시 회신부탁드립니다." (계장님 에어리스트 메일 문구)
KIM_FRI = '{인사}\n하기 내용으로 금주 금요일 에어 리스트 송부 드립니다.\n\n{에어}\n\n미대응시 회신부탁드립니다.\n\n감사합니다.'
KIM = [
 ["공통참조", "ejkim@kdaea.com, hjnam@kdaea.com", "모든 메일에 들어가는 참조 (황경진 퇴사로 제외)"],
 ["발신자소개", "대아홀딩스 김민지 계장입니다.", "출하 요청 메일 인사 뒤에 붙는 문구"],
 ["출하요청인사", "수고많으십니다.", "출하 요청 메일 첫 줄 인사. 뒤에 발신자소개가 붙음 (계장님 기존 메일 문구)"],
 ["내업체제외", "김해반도, 대아산업, 대일CST, 번영하이테크, 성우실업, 연호엠에스, 위성단자, 진영반도, 태양기전, 태양단자, 필룩스", "'내 업체만'을 켰을 때 빼는 업체(남효주 담당). 여기 없는 업체는 모두 내 업체. 새 업체는 자동으로 포함됨"],
 *[[r[0], KIM_FRI, r[2]] if r[0] == "금요에어본문" else [r[0], NAM_SHIP, r[2]] if r[0] == "출하요청본문" else r for r in COMMON],
 ["주문서제목형식", "{업체}-{PO}", "주문서 메일 제목. 예: 기성-47198 (PO 여러 개면 쉼표로 이어짐)"],
 ["주문서첨부이름", "{업체}-{PO}.pdf", "첨부 PDF 파일명. 예: 기성-47198.pdf"],
 ["주문서본문", "수고많으십니다. 대아홀딩스 김민지 계장입니다.\n\n발주서 첨부드립니다.\n\n{추가문구}\n\n감사합니다.",
  "주문서 메일 본문(줄바꿈 Alt+Enter). {추가문구}=업체 시트 주문서추가문구(없으면 그 줄 삭제)"],
 ["서명", "D.E.TECH / DAE-A HOLDINGS CO.,LTD\nMIN JI KIM(金 敏 智)\nTEL : 055-296-1677~8\nFAX : 055-296-1679\nMOBILE : 010-2992-3907\nMAIL : minji3907@kdaea.com", "Outlook 기본 서명이 없을 때만 사용"],
 ["본문굵게", "Y", "Y: 본문 전체 굵게 (계장님 기존 메일 스타일)"],
 ["본문크기", "11", "본문 글자 크기(pt). 계장님 기존 메일 11pt"],
 ["긴급메일업체", "KET", "주간 '긴급 자재의 건' 메일을 만들 업체(업체 시트의 이름). 비우면 만들지 않음. 브라우저 버전 전용"],
 ["긴급제목형식", "대아홀딩스 {월}월 {주}째주 긴급 자재의 건", "긴급 자재 메일 제목. {월}, {주}가 숫자로 바뀜"],
 ["긴급본문", "수고많으십니다. 대아홀딩스 김민지 계장입니다.\n\n하기 긴급 자재 건 납기 확인 후 회신 부탁드립니다.\n\n{표}\n\n감사합니다.",
  "긴급 자재 메일 본문. {표} 자리에 NO·품목명·미납수량 합계·AIR 수량·부족일정 표가 들어감"],
]

OVR = [["(예) KET-12345", "태양단자", "KET 품목 중 태양단자 경유 건. 품목 코드로 업체를 직접 지정 (MAKER보다 우선)"]]

def web_edits(path, strip_greeting):
    """이미 있는 엑셀의 업체 시트가 VENDORS 와 다른 업체 이름 목록 (브라우저에서 고쳐 올린 흔적)"""
    from openpyxl import load_workbook
    ws = load_workbook(path)["업체"]
    rows = list(ws.iter_rows(values_only=True)); hdr = [str(c or "").strip() for c in rows[0]]
    cur = {}
    for r in rows[1:]:
        name = str(r[0] or "").strip()
        if name and not name.startswith("※"):
            cur[name] = {h: str(v or "").strip() for h, v in zip(hdr, r)}
    diff = []
    for v in VENDORS:
        v = list(v)
        v[4] = ""
        if strip_greeting:
            v[3] = ""
        c = cur.pop(v[0], None)
        if c is None or any(c.get(h, "") != str(x).strip() for h, x in zip(HDR, v)):
            diff.append(v[0])
    return diff + list(cur)


if __name__ == "__main__":
    for name, st in (("config.xlsx", NAM), ("config_kim.xlsx", KIM)):
        p = os.path.join(HERE, name)
        if os.path.exists(p) and "--force" not in sys.argv:
            print(f"{p} 가 이미 있습니다. 다시 만들려면 --force"); continue
        if os.path.exists(p) and "--discard-web-edits" not in sys.argv:
            d = web_edits(p, name == "config_kim.xlsx")
            if d:
                print(f"{p}: 엑셀의 업체 시트가 VENDORS 와 다릅니다 → 만들지 않음. 다른 업체: {', '.join(d)}")
                print("   (브라우저에서 고쳐 올린 내용으로 보입니다. VENDORS 에 옮긴 뒤 다시 실행하거나, 버리려면 --discard-web-edits)"); continue
        build(p, st, OVR, strip_greeting=(name == "config_kim.xlsx"))
