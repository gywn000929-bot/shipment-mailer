# -*- coding: utf-8 -*-
"""python -m unittest tests.test_inbox_router  (Outlook 없이 가짜 메일함으로 확인)"""
import datetime as dt, json, os, sys, tempfile, unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE)); sys.path.insert(0, HERE)
import inbox_router as ir
import make_inbox_fixture as fx


class T(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        os.environ["INBOX_SAVE_ROOT"] = os.path.join(self.tmp, "메일첨부")
        self.fix = os.path.join(self.tmp, "fx.json")
        with open(self.fix, "w", encoding="utf-8") as f:
            json.dump(fx.build("2026-12-15"), f, ensure_ascii=False)
        self.now = dt.datetime(2026, 12, 15, 16, 0)   # 오후: 오늘 거래명세서를 봄
        self.rules = ir.load_rules(os.path.join(os.path.dirname(HERE), "inbox_rules.json"))

    def test_classify_and_save(self):
        src = ir.FakeSource(self.fix)
        r = ir.run(src, self.rules, days=1, now=self.now, log=lambda *a: None)
        by = {m["id"]: m for m in r["mails"]}
        kind = {m["subject"][:12]: m["type"] for m in r["mails"]}
        types = {m["type"] for m in r["mails"]}
        self.assertEqual(len(r["mails"]), 8)                       # 오늘 받은 8통 (어제 거래명세서는 제외)
        self.assertIn("ket_ship", types)
        t = {m["subject"]: m["type"] for m in r["mails"]}
        self.assertEqual(t["NEW PO HOLDINGS>>F1DTP261214-007"], "new_po")
        self.assertEqual(t["Report Invoice : F2DAE261127DT-EX(D)"], "invoice")
        self.assertEqual(t["RE: REQUEST AIR ETD 18-DEC-26 ( F1+F2 )"], "th_request")
        self.assertEqual(t["RE: 대아홀딩스 12월 3째주 출하 요청의 건"], "vendor_reply")
        self.assertEqual(t["업체 변경 요청의 건"], "internal")
        self.assertTrue(any(v == "customs" for k, v in t.items() if "수입필증" in k))
        self.assertTrue(any(v == "forwarder" for k, v in t.items() if "HS GLOBAL" in k))
        # 첨부: 서명 로고(png)는 빼고 저장, 이름 규칙
        inv = [m for m in r["mails"] if m["type"] == "invoice"][0]
        self.assertEqual([f["name"] for f in inv["files"]], ["F2DAE261127DT-EX(D).xlsx"])
        ket = [m for m in r["mails"] if m["type"] == "ket_ship"][0]["files"][0]
        self.assertTrue(ket["id"].startswith("2026-12-15/KET 출하내역/1215_KET_"), ket["id"])
        self.assertTrue(os.path.isfile(os.path.join(r["root"], ket["id"])))
        self.assertTrue(os.path.isfile(os.path.join(r["root"], "today.json")))
        self.assertTrue(os.path.isfile(os.path.join(r["root"], "오늘할일.html")))
        # 거래명세서: 필룩스는 어제만 왔음 → 오늘 안 온 업체
        self.assertEqual([v["name"] for v in r["statements"]["missing"]], ["필룩스"])
        self.assertEqual(r["statements"]["missing"][0]["addr"], "gotn@feelux.com")

    def test_followups(self):
        src = ir.FakeSource(self.fix)
        r = ir.run(src, self.rules, days=1, now=self.now, log=lambda *a: None)
        subj = [x["subject"] for x in r["followups"]]
        self.assertIn("대아홀딩스 미입고 자재 출하 요청의 건", subj)    # 2근무일 답 없음
        self.assertIn("F2 air request qty for YEONHO", subj)           # 태국 질의 (사내) 답 없음
        self.assertNotIn("대아홀딩스 12월 3째주 출하 요청의 건", subj)  # 더콘이 답함
        self.assertNotIn("Re: NEW PO HOLDINGS>>F1DTP261210-001", subj)  # 단순 수신 확인
        self.assertEqual(r["waiting"], 1)                               # 오늘 보낸 요청
        th = [x for x in r["followups"] if x["subject"].startswith("F2")][0]
        self.assertEqual(th["lang"], "en")

    def test_drafts_once(self):
        src = ir.FakeSource(self.fix)
        r = ir.run(src, self.rules, days=1, make_drafts=True, now=self.now, log=lambda *a: None)
        kinds = sorted(d["kind"] for d in r["drafts"])
        self.assertEqual(kinds, ["NEW PO 수신 확인", "거래명세서 요청"])
        self.assertEqual(src.drafts[0]["text"], "Received. Thanks.")
        req = [d for d in src.drafts if "to" in d][0]
        self.assertEqual(req["to"], ["gotn@feelux.com"])
        self.assertTrue(req["text"].startswith("안녕하세요")); self.assertIn("금일 입고된", req["text"])
        # 다시 돌려도 같은 초안은 또 만들지 않음
        src2 = ir.FakeSource(self.fix)
        r2 = ir.run(src2, self.rules, days=1, make_drafts=True, now=self.now, log=lambda *a: None)
        self.assertEqual(r2["drafts"], []); self.assertEqual(src2.drafts, [])

    def test_statement_morning(self):
        # 아침(15시 전)에는 지난 근무일 거래명세서를 본다: 필룩스는 12/14에 보냈으므로 안 온 업체 아님
        r = ir.run(ir.FakeSource(self.fix), self.rules, days=1, make_drafts=True, now=dt.datetime(2026, 12, 15, 9, 0), log=lambda *a: None)
        self.assertEqual(r["statements"]["missing"], []); self.assertEqual(r["statements"]["received"], ["필룩스"])
        self.assertEqual(r["statements"]["word"], "전일")

    def test_dry_run_no_save(self):
        src = ir.FakeSource(self.fix)
        r = ir.run(src, self.rules, days=1, dry_run=True, make_drafts=True, now=self.now, log=lambda *a: None)
        self.assertTrue(os.path.isfile(r["csv"]))
        self.assertFalse(os.path.exists(os.path.join(r["root"], "today.json")))
        self.assertEqual(src.drafts, [])

    def test_since_last_run(self):
        q = lambda *a: None
        r1 = ir.run(ir.FakeSource(self.fix), self.rules, now=self.now, log=q)           # 처음: 지난 근무일(월)부터
        self.assertEqual(r1["since"], "2026-12-14 00:00"); self.assertEqual(len(r1["mails"]), 9)
        r2 = ir.run(ir.FakeSource(self.fix), self.rules, now=self.now + dt.timedelta(hours=3), log=q)
        self.assertEqual(r2["since"], r1["since"]); self.assertEqual(len(r2["mails"]), 9)   # 같은 날 다시: 아침 범위 그대로
        self.assertEqual(r2["saved"], 0)                                                   # 첨부는 다시 저장하지 않음
        r3 = ir.run(ir.FakeSource(self.fix), self.rules, now=self.now + dt.timedelta(days=1), log=q)
        self.assertEqual(r3["since"], "2026-12-15 18:55"); self.assertEqual(r3["mails"], [])  # 다음 날: 지난번 정리 뒤로

    def test_followup_drafts(self):
        src = ir.FakeSource(self.fix)
        res = ir.followup_drafts([{"key": "s-th", "subject": "F2 air request qty"}, {"key": "s-ship-b", "subject": "미입고 자재 출하 요청의 건"}],
                                 self.rules, source=src, log=lambda *a: None)
        self.assertTrue(all(x["ok"] for x in res))
        self.assertTrue(src.drafts[0]["text"].startswith("Dear"))
        self.assertTrue(src.drafts[1]["text"].startswith("안녕하세요"))

    def test_ship_reply_draft(self):
        # 아침에 만든 "Received. Thanks." 초안이 있으면 그 초안에 선적 가능일을 채우고, 없으면 새 회신 초안
        src = ir.FakeSource(self.fix)
        r = ir.run(src, self.rules, days=1, make_drafts=True, now=self.now, log=lambda *a: None)
        po = [m for m in r["mails"] if m["type"] == "new_po"][0]
        self.assertTrue(po.get("key"))                                          # 태국 PO는 메일 키를 넘김
        self.assertNotIn("key", [m for m in r["mails"] if m["type"] == "invoice"][0])
        n = len(src.drafts)
        text = "Received. Thanks.\nIt can be shipped by air ETD 18-Dec."
        out = ir.ship_reply_draft(po["key"], po["subject"], text, self.rules, source=src, log=lambda *a: None)
        self.assertTrue(out["updated"]); self.assertEqual(len(src.drafts), n)
        self.assertEqual([d for d in src.drafts if d.get("reply_to") == po["key"]][0]["text"], text)
        out2 = ir.ship_reply_draft("other-mail", "RE: X", text, self.rules, source=src, log=lambda *a: None)
        self.assertFalse(out2["updated"]); self.assertEqual(len(src.drafts), n + 1)
        with self.assertRaises(RuntimeError):
            ir.ship_reply_draft("", "x", text, self.rules, source=src, log=lambda *a: None)

    def test_workdays(self):
        self.assertEqual(ir.workdays_between(dt.date(2026, 12, 11), dt.date(2026, 12, 14)), 1)   # 금→월
        self.assertEqual(ir.prev_workday(dt.date(2026, 12, 14)), dt.date(2026, 12, 11))


if __name__ == "__main__":
    unittest.main()
