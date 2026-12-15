# -*- coding: utf-8 -*-
"""아침 메일 정리 테스트용 가짜 메일함(JSON). Outlook 없이 inbox_router.py / today.html 을 확인할 때 쓴다.
사용: python tests/make_inbox_fixture.py 출력.json [기준날짜 2026-12-15]"""
import base64, io, json, sys, datetime as dt
import openpyxl


def xlsx(rows):
    wb = openpyxl.Workbook(); ws = wb.active
    for r in rows:
        ws.append(r)
    b = io.BytesIO(); wb.save(b)
    return base64.b64encode(b.getvalue()).decode()


def build(day):
    d0 = dt.datetime.fromisoformat(day)
    t = lambda days, h, m=0: (d0 + dt.timedelta(days=days, hours=h, minutes=m)).isoformat()
    ket = xlsx([["판매처명", "납품번호", "자재번호", "PO번호", "출고일", "수량", "단가", "금액", "납기요청일"],
                ["대아홀딩스 주식회사", "D1", "610455T-002", "태국1(12/09~12/30)", d0.strftime("%Y.%m.%d"), 4000, 10, 40000, ""],
                ["대아홀딩스 주식회사", "D2", "685432", "태국1(12/09~12/30)", d0.strftime("%Y.%m.%d"), 1000, 10, 10000, ""]])
    inv = xlsx([["ITEM CD", "ITEM NM", "QTY"], ["A-1", "PHR-8", 100]])
    po = xlsx([["Order No", "Seq", "Item cd", "Item nm", "Item spec", "Maker Nm", "Unit", "Qty", "Delivery date"],   # 태국 주문서 (선적 가능일 회신 시험)
               ["F1DTP261214-007", 1, "M010-000101", "PHR-8", "", "JST", "PCS", 2000, (d0 + dt.timedelta(days=5)).strftime("%Y-%m-%d")],
               ["F1DTP261214-007", 2, "M020-000202", "MG610455T", "", "KET", "PCS", 5000, (d0 + dt.timedelta(days=60)).strftime("%Y-%m-%d")]])
    pdf = base64.b64encode(b"%PDF-1.4\n% fake\n").decode()
    logo = base64.b64encode(b"\x89PNG" + b"0" * 100).decode()
    me = "me@kdaea.com"
    inbox = [
        {"entry_id": "in-ket", "conv_id": "c-ket", "subject": f"[한국단자]_(대아홀딩스 주식회사)_({d0:%Y%m%d}) 출하내역", "sender_name": "RPA1", "sender_addr": "rpa1@ket.com",
         "received": t(0, 8, 40), "body": "출하내역 송부", "attachments": [{"name": f"대아홀딩스 주식회사_{d0:%Y%m%d}.xlsx", "b64": ket}]},
        {"entry_id": "in-po", "conv_id": "c-po", "subject": "NEW PO HOLDINGS>>F1DTP261214-007", "sender_name": "Ning", "sender_addr": "purchase05@kdaea.com",
         "received": t(0, 2, 2), "body": "Please see new PO", "attachments": [{"name": "F1DTP261214-007.xlsx", "b64": po}]},
        {"entry_id": "in-inv", "conv_id": "c-inv", "subject": "Report Invoice : F2DAE261127DT-EX(D)", "sender_name": "Ying", "sender_addr": "pu-a.k.aun@kdaea.com",
         "received": t(0, 6, 47), "body": "invoice report", "attachments": [{"name": "F2DAE261127DT-EX(D).xlsx", "b64": inv}, {"name": "image001.png", "b64": logo}]},
        {"entry_id": "in-cus", "conv_id": "c-cus", "subject": "12-15 대아홀딩스 MS2612006 수입필증/우진 RE: [무브맥스] 대아홀딩스/ 방콕-부산/ LCL", "sender_name": "WOOJIN CUSTOMS BROKER", "sender_addr": "woojin@example.com",
         "received": t(0, 7, 20), "body": "필증 송부", "attachments": [{"name": "수입필증.pdf", "b64": pdf}]},
        {"entry_id": "in-fw", "conv_id": "c-fw", "subject": "HS GLOBAL / 대아홀딩스 인천~방콕 항공 스케줄 송부 - ETD 12/16", "sender_name": "김나연", "sender_addr": "ellie@hs-global.co.kr",
         "received": t(0, 0, 44), "body": "스케줄", "attachments": []},
        {"entry_id": "in-req", "conv_id": "c-req", "subject": "RE: REQUEST AIR ETD 18-DEC-26 ( F1+F2 )", "sender_name": "Ning", "sender_addr": "purchase05@kdaea.com",
         "received": t(0, 1, 9), "body": "update", "attachments": []},
        {"entry_id": "in-vend", "conv_id": "c-ship-a", "subject": "RE: 대아홀딩스 12월 3째주 출하 요청의 건", "sender_name": "더콘INTL", "sender_addr": "theconn@theconnintl.co.kr",
         "received": t(0, 8, 12), "body": "출하 가능합니다", "attachments": []},
        {"entry_id": "in-int", "conv_id": "c-int", "subject": "업체 변경 요청의 건", "sender_name": "Kim Min-Ji", "sender_addr": "minji@kdaea.com",
         "received": t(0, 7, 46), "body": "확인 부탁", "attachments": []},
        {"entry_id": "in-old-st", "conv_id": "c-st-old", "subject": "261214 대아홀딩스 주식회사 거래명세서 송부의 건", "sender_name": "이해수", "sender_addr": "gotn@feelux.com",
         "received": t(-1, 6, 53), "body": "거래명세서", "attachments": [{"name": "거래명세서_1214.pdf", "b64": pdf}]},
    ]
    sent = [
        # 답 온 요청 (더콘이 회신)
        {"entry_id": "s-ship-a", "conv_id": "c-ship-a", "subject": "대아홀딩스 12월 3째주 출하 요청의 건", "sender_addr": me, "received": t(-1, 1, 8),
         "to": ["theconn@theconnintl.co.kr"], "cc": [], "to_names": ["더콘INTL"], "body": "안녕하세요\n\n아래 품목 출하 부탁드립니다.\n\n감사합니다."},
        # 답 안 온 요청 (2근무일 전)
        {"entry_id": "s-ship-b", "conv_id": "c-ship-b", "subject": "대아홀딩스 미입고 자재 출하 요청의 건", "sender_addr": me, "received": t(-2, 6, 40),
         "to": ["sales@vendor-b.co.kr"], "cc": [], "to_names": ["번영하이테크"], "body": "안녕하세요\n\n미입고 자재 출하 일정 회신 부탁드립니다.\n\n감사합니다."},
        # 답 안 온 태국 질의 (영문)
        {"entry_id": "s-th", "conv_id": "c-th", "subject": "F2 air request qty for YEONHO", "sender_addr": me, "received": t(-1, 2, 0),
         "to": ["purchase05@kdaea.com"], "cc": [], "to_names": ["Ning"], "body": "Dear Ning,\n\nF2 air request qty seems too high. Could you check?\n\nThank you."},
        # 오늘 보낸 요청 (아직 기다리는 중)
        {"entry_id": "s-today", "conv_id": "c-today", "subject": "대아홀딩스 발주 취소 요청의 건", "sender_addr": me, "received": t(0, 0, 6),
         "to": ["x@vendor-c.com"], "cc": [], "to_names": ["C업체"], "body": "안녕하세요\n\n발주 취소 부탁드립니다."},
        # 단순 수신 확인 (요청 아님)
        {"entry_id": "s-ack", "conv_id": "c-ack", "subject": "Re: NEW PO HOLDINGS>>F1DTP261210-001", "sender_addr": me, "received": t(-2, 2, 0),
         "to": ["purchase05@kdaea.com"], "cc": [], "to_names": ["Ning"], "body": "Received. Thanks.\n\nFrom: Ning\nSent: ...\nPlease confirm"},
    ]
    return {"me": me, "inbox": inbox, "sent": sent}


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else "inbox_fixture.json"
    day = sys.argv[2] if len(sys.argv) > 2 else "2026-12-15"
    with open(out, "w", encoding="utf-8") as f:
        json.dump(build(day), f, ensure_ascii=False, indent=1)
    print(out)
