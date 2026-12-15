# -*- coding: utf-8 -*-
"""
아침 메일 정리 + 답이 안 온 요청 추적 (클래식 Outlook, 이 PC 안에서만)

  1) 지난번 정리 뒤로 받은 메일을 inbox_rules.json 규칙으로 나눈다
     (KET 출하내역, 거래명세서, 태국 NEW PO, 인보이스, 필증·면장, 태국 REQUEST, 포워더, RoHS·성적서 ...)
  2) 첨부를  메일첨부\\날짜\\종류\\MMDD_업체_원래이름  으로 저장한다
  3) 매일 오는 업체의 거래명세서가 아직 안 왔으면 목록에 올린다
  4) 보낸 편지함에서 회신을 기다리는 요청을 찾아, 하루(근무일) 넘게 답이 없는 것만 모은다
  5) 결과를 today.json + 오늘할일.html 로 남긴다 (GitHub 화면 today.html 이 메일 작성기 프로그램을 통해 읽음)
  6) --drafts 를 주면 정형 회신(NEW PO 수신 확인, 거래명세서 요청)을 임시 보관함에 "초안"으로만 넣는다

메일은 보내지 않는다. 이동·삭제·읽음 표시·플래그도 바꾸지 않는다. 읽기 + 첨부 저장 + 초안 저장만 한다.

사용:
  python inbox_router.py                 # 지난번 정리 뒤 받은 메일 (처음이면 지난 근무일부터)
  python inbox_router.py --days 3        # 최근 3일
  python inbox_router.py --drafts        # 정형 회신 초안도 만들기
  python inbox_router.py --dry-run       # 저장·초안 없이 분류 결과 CSV만 (메일첨부\\분류결과_*.csv)
"""
import argparse, csv, datetime as dt, hashlib, html as htmlmod, json, os, re, sys

HERE = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
PAGES = "https://gywn000929-bot.github.io/shipment_mailer-/"


# ---------------------------------------------------------------- 규칙
def load_rules(path=None):
    for p in ([path] if path else [os.path.join(HERE, "inbox_rules.local.json"), os.path.join(HERE, "inbox_rules.json")]):
        if p and os.path.isfile(p):
            with open(p, encoding="utf-8") as f:
                return json.load(f)
    raise FileNotFoundError("inbox_rules.json 이 없습니다.")


def save_root(rules):
    env = os.environ.get("INBOX_SAVE_ROOT")
    return os.path.abspath(os.path.expanduser(env or rules.get("save_root") or "~/Documents/메일첨부"))


def domain(addr):
    return (addr or "").lower().rsplit("@", 1)[-1] if "@" in (addr or "") else ""


def is_internal(addr, rules):
    d = domain(addr)
    return bool(d) and any(d == x or d.endswith("." + x) for x in rules.get("internal_domains", []))


def _has(text, words):
    t = (text or "").lower()
    return any(w.lower() in t for w in words or [])


def classify(mail, rules):
    """메일 하나 → 규칙(dict). 위에서부터 처음 맞는 것."""
    subj, sender = mail.get("subject") or "", (mail.get("sender_addr") or "") + " " + (mail.get("sender_name") or "")
    internal = is_internal(mail.get("sender_addr"), rules)
    for t in rules["types"]:
        conds = []
        if "subject" in t: conds.append(_has(subj, t["subject"]))
        if "subject_re" in t: conds.append(any(re.search(x, subj, re.I) for x in t["subject_re"]))
        if "sender" in t: conds.append(_has(sender, t["sender"]))
        if t.get("need") == "all":
            ok = all(conds) if conds else True
        else:
            ok = any(conds) if conds else True
        if t.get("internal") and not internal: ok = False
        if t.get("external") and internal: ok = False
        if ok:
            return t
    return rules["types"][-1]


def vendor_of(mail, rules):
    d = domain(mail.get("sender_addr"))
    for k, v in (rules.get("vendor_names") or {}).items():
        if d == k or d.endswith("." + k):
            return v
    name = re.sub(r"\(.*?\)|[\"']", "", mail.get("sender_name") or "").strip()
    return name or d.split(".")[0] or "보낸사람"


def safe_name(s, n=80):
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", s or "").strip(" .")
    return (s[:n]).strip() or "file"


def short_id(entry_id):
    return hashlib.sha1((entry_id or "").encode()).hexdigest()[:12]


# ---------------------------------------------------------------- 근무일
def prev_workday(d):
    d = d - dt.timedelta(days=1)
    while d.weekday() >= 5:
        d -= dt.timedelta(days=1)
    return d


def workdays_between(a, b):
    """a 날짜 다음날부터 b 날짜까지 근무일(월~금) 수. 같은 날이면 0."""
    n, d = 0, a
    while d < b:
        d += dt.timedelta(days=1)
        if d.weekday() < 5:
            n += 1
    return n


# ---------------------------------------------------------------- 보낸 요청 / 회신
QUOTE_MARK = re.compile(r"(-{3,}\s*(Original Message|원본 메시지)|^\s*(From|보낸 사람|보낸사람|발신)\s*[:：]|^\s*On .{5,80} wrote:|^_{8,})", re.I | re.M)


def top_text(body):
    """회신 본문에서 위에 새로 쓴 부분만 (인용 앞까지)"""
    b = body or ""
    m = QUOTE_MARK.search(b)
    return (b[:m.start()] if m else b)[:1500]


ACK = re.compile(r"^\s*(received|noted|well received|thank|thanks|ok|okay|감사합니다|확인했습니다|확인하였습니다|잘 받았습니다|수고하세요)[\s.!,~]*", re.I)


def is_request(sent, rules):
    fu = rules.get("followup", {})
    if _has(sent.get("subject"), fu.get("ignore_subject")):
        return False
    top = top_text(sent.get("body"))
    sig_cut = re.split(r"\n\s*(감사합니다|Best regards|Regards|Thank you|Thanks)[.!]?\s*\n", top, maxsplit=1)[0]
    if len(sig_cut.strip()) < 80 and ACK.match(sig_cut.strip()) and "?" not in sig_cut:
        return False
    return _has(sig_cut, fu.get("request_words"))


def norm_subject(s):
    s = s or ""
    while True:
        t = re.sub(r"^\s*(re|fw|fwd|회신|전달|답장|\[re\]|\[fw\])\s*[:：]?\s*", "", s, flags=re.I)
        t = re.sub(r"^\s*\[(re|fw)\]\s*", "", t, flags=re.I)
        if t == s:
            return re.sub(r"\s+", " ", s).strip().lower()
        s = t


def same_thread(a, b):
    if a.get("conv_id") and b.get("conv_id"):
        return a["conv_id"] == b["conv_id"]
    return norm_subject(a.get("subject")) == norm_subject(b.get("subject"))


def find_followups(sent_mails, inbox_mails, me, rules, now):
    """답을 기다리는 요청 중 wait_workdays 근무일 넘게 회신이 없는 것.
    같은 대화에서는 내가 마지막으로 보낸 요청만 본다. 그 뒤에 받는사람(또는 같은 회사) 누구든 답하면 회신 온 것."""
    fu = rules.get("followup", {})
    wait = int(fu.get("wait_workdays", 1))
    me = (me or "").lower()
    # 대화별 내 마지막 메일 (요청이든 아니든: 요청 뒤에 내가 "감사합니다"로 닫았으면 그 대화는 끝난 것)
    last = {}
    for s in sent_mails:
        k = s.get("conv_id") or norm_subject(s.get("subject"))
        if k not in last or s["received"] > last[k]["received"]:
            last[k] = s
    due, waiting = [], 0
    for s in last.values():
        if not is_request(s, rules):
            continue
        rcpt = [a.lower() for a in (s.get("to") or []) + (s.get("cc") or []) if a and a.lower() != me]
        if not rcpt:
            continue
        rdom = {domain(a) for a in rcpt}
        all_internal = all(is_internal(a, rules) for a in rcpt)

        def answers(r):
            if r["received"] <= s["received"] or not same_thread(r, s):
                return False
            fa = (r.get("sender_addr") or "").lower()
            if not fa or fa == me:
                return False
            return all_internal or fa in rcpt or domain(fa) in rdom
        if any(answers(r) for r in inbox_mails):
            continue
        age = workdays_between(s["received"].date(), now.date())
        if age < wait:
            waiting += 1
            continue
        names = s.get("to_names") or s.get("to") or []
        due.append({"key": s.get("entry_id"), "id": short_id(s.get("entry_id")), "subject": s.get("subject") or "",
                    "sent": s["received"].strftime("%Y-%m-%d %H:%M"), "age_workdays": age,
                    "to": ", ".join(names[:3]) + (f" 외 {len(names) - 3}" if len(names) > 3 else ""),
                    "lang": "ko" if re.search(r"[가-힣]", s.get("subject") or "") else "en",
                    "snippet": re.sub(r"\s+", " ", top_text(s.get("body")))[:160]})
    due.sort(key=lambda x: x["sent"])
    return due, waiting


# ---------------------------------------------------------------- 상태
def load_state(root):
    p = os.path.join(root, "_state.json")
    try:
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"last_run": None, "drafted": [], "saved": {}}


def save_state(root, st):
    st["drafted"] = st.get("drafted", [])[-2000:]
    saved = st.get("saved", {})
    if len(saved) > 5000:
        st["saved"] = dict(list(saved.items())[-4000:])
    with open(os.path.join(root, "_state.json"), "w", encoding="utf-8") as f:
        json.dump(st, f, ensure_ascii=False, indent=1)


# ---------------------------------------------------------------- 실행
def skip_attachment(att, rules):
    sk = rules.get("skip_attachments", {})
    name = (att.get("name") or "").lower()
    ext = os.path.splitext(name)[1]
    if ext in [e.lower() for e in sk.get("ext", [])]:
        return True
    if ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp") and (att.get("size") or 0) < int(sk.get("image_under_kb", 60)) * 1024:
        return True   # 서명 안 로고·본문 그림
    return False


def _print(t, kind="info"):
    print(t)


def run(source, rules=None, days=None, make_drafts=False, dry_run=False, now=None, log=_print):
    rules = rules or load_rules()
    now = now or dt.datetime.now()
    root = save_root(rules)
    os.makedirs(root, exist_ok=True)
    st = load_state(root)
    win = st.get("window") or {}
    if days:
        since = dt.datetime.combine(now.date() - dt.timedelta(days=int(days) - 1), dt.time())
    elif win.get("day") == now.date().isoformat():
        since = dt.datetime.fromisoformat(win["since"])     # 오늘 두 번째 정리부터는 아침과 같은 범위(새 메일만 더해짐)
    elif st.get("last_run"):
        since = dt.datetime.fromisoformat(st["last_run"]) - dt.timedelta(minutes=5)
    else:
        since = dt.datetime.combine(prev_workday(now.date()), dt.time())
    if not days and not dry_run:
        st["window"] = {"day": now.date().isoformat(), "since": since.isoformat(timespec="seconds")}
    lookback = int(rules.get("followup", {}).get("lookback_days", 7))
    reply_since = min(since, now - dt.timedelta(days=lookback + 1))
    me = source.me()
    log(f"[메일 정리] {since:%m/%d %H:%M} 이후 받은 메일을 봅니다")

    inbox = source.inbox(reply_since, since)
    sent = source.sent(now - dt.timedelta(days=lookback))
    new = [m for m in inbox if m["received"] >= since]
    log(f"  받은 메일 {len(new)}통 (회신 확인용 {len(inbox)}통), 보낸 메일 {len(sent)}통")

    types = {t["key"]: t for t in rules["types"]}
    out_mails, counts, saved_n = [], {}, 0
    for m in sorted(new, key=lambda x: x["received"]):
        t = classify(m, rules)
        counts[t["key"]] = counts.get(t["key"], 0) + 1
        files = []
        for a in m.get("attachments") or []:
            if skip_attachment(a, rules):
                continue
            rel = os.path.join(m["received"].strftime("%Y-%m-%d"), safe_name(t["label"]),
                               f"{m['received']:%m%d}_{safe_name(vendor_of(m, rules), 20)}_{safe_name(a['name'])}")
            key = f"{m.get('entry_id')}|{a['name']}"
            if key in st["saved"] and os.path.isfile(os.path.join(root, st["saved"][key])):
                rel = st["saved"][key]
            elif not dry_run:
                path = os.path.join(root, rel)
                base, ext = os.path.splitext(path); k = 2
                while os.path.exists(path):
                    path = f"{base} ({k}){ext}"; k += 1
                os.makedirs(os.path.dirname(path), exist_ok=True)
                try:
                    source.save_attachment(m, a, path)
                except Exception as e:
                    log(f"  ⚠ 첨부 저장 실패: {a['name']} ({e})", "warn")
                    continue
                rel = os.path.relpath(path, root)
                st["saved"][key] = rel
                saved_n += 1
            files.append({"id": rel.replace("\\", "/"), "name": a["name"], "size": a.get("size") or 0})
        out_mails.append({"id": short_id(m.get("entry_id")), "received": m["received"].strftime("%Y-%m-%d %H:%M"),
                          "sender": m.get("sender_name") or m.get("sender_addr") or "", "sender_addr": m.get("sender_addr") or "",
                          "vendor": vendor_of(m, rules), "subject": m.get("subject") or "", "type": t["key"], "files": files,
                          # 태국 PO·REQUEST는 선적 가능일 회신(ship-reply.html)이 원 메일에 전체 회신 초안을 만들 수 있게 메일 키를 넘긴다
                          **({"key": m.get("entry_id")} if t["key"] in ("new_po", "th_request") else {})})

    # 거래명세서: 매일 오는 업체 중 아직 안 온 곳. 오후(check_after) 전에는 지난 근무일 것, 뒤에는 오늘 것을 본다
    sreq = rules.get("statement_request", {})
    after = dt.time.fromisoformat(sreq.get("check_after", "15:00"))
    st_day = now.date() if now.time() >= after else prev_workday(now.date())
    st_word = "금일" if st_day == now.date() else "전일"
    today0 = dt.datetime.combine(st_day, dt.time())
    st_got, st_missing = [], []
    for v in rules.get("statement_vendors", []):
        hits = [m for m in inbox if classify(m, rules)["key"] == "statement" and _has(m.get("sender_addr"), v["match"])]
        got_today = [m for m in hits if m["received"] >= today0]
        if got_today:
            st_got.append(v["name"])
        else:
            last = max(hits, key=lambda m: m["received"]) if hits else None
            st_missing.append({"name": v["name"], "last": last["received"].strftime("%m/%d") if last else "",
                               "addr": last.get("sender_addr") if last else ""})

    followups, waiting = find_followups(sent, inbox, me, rules, now)

    drafts = []
    if make_drafts and not dry_run:
        # NEW PO 수신 확인: 내가 아직 답하지 않은 것만
        for m in new:
            if classify(m, rules)["key"] != "new_po" or m.get("entry_id") in st["drafted"]:
                continue
            if any(same_thread(s, m) and s["received"] > m["received"] for s in sent):
                continue
            try:
                source.reply_draft(m, rules.get("new_po_reply", "Received. Thanks."))
                st["drafted"].append(m.get("entry_id"))
                drafts.append({"kind": "NEW PO 수신 확인", "subject": "RE: " + (m.get("subject") or ""), "to": m.get("sender_name") or ""})
            except Exception as e:
                log(f"  ⚠ 초안 실패: {m.get('subject')} ({e})", "warn")
        # 거래명세서 요청: 오늘 아직 안 온 업체 (오늘 한 번만)
        for v in st_missing:
            k = f"statement|{v['name']}|{st_day:%Y-%m-%d}"
            if not v["addr"] or k in st["drafted"]:
                continue
            try:
                source.new_draft([v["addr"]], sreq.get("subject", "거래명세서 요청의 건"), sreq.get("body", "").replace("{day}", st_word))
                st["drafted"].append(k)
                drafts.append({"kind": "거래명세서 요청", "subject": sreq.get("subject", ""), "to": v["name"]})
            except Exception as e:
                log(f"  ⚠ 초안 실패: {v['name']} 거래명세서 요청 ({e})", "warn")

    result = {
        "generated": now.strftime("%Y-%m-%d %H:%M"), "since": since.strftime("%Y-%m-%d %H:%M"), "root": root,
        "dry_run": bool(dry_run),
        "types": [{"key": t["key"], "label": t["label"], "page": t.get("page", ""), "slot": t.get("slot", ""),
                   "count": counts.get(t["key"], 0)} for t in rules["types"]],
        "mails": list(reversed(out_mails)), "saved": saved_n,
        "statements": {"day": st_day.isoformat(), "word": st_word, "received": st_got, "missing": st_missing},
        "followups": followups, "waiting": waiting, "drafts": drafts,
    }
    if dry_run:
        p = os.path.join(root, f"분류결과_{now:%Y%m%d_%H%M}.csv")
        with open(p, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(["받은 시각", "종류", "업체", "보낸 사람", "제목", "첨부"])
            for m in out_mails:
                w.writerow([m["received"], types[m["type"]]["label"], m["vendor"], m["sender"], m["subject"], " / ".join(x["name"] for x in m["files"])])
        result["csv"] = p
        log(f"[미리보기] 분류 결과 CSV: {p}")
    else:
        st["last_run"] = now.isoformat(timespec="seconds")
        save_state(root, st)
        with open(os.path.join(root, "today.json"), "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=1)
        write_html(result, os.path.join(root, "오늘할일.html"))
    etc = counts.get("etc", 0)
    log(f"[메일 정리 끝] 첨부 {saved_n}개 저장 · 답 안 온 요청 {len(followups)}건 · 초안 {len(drafts)}통"
        + (f" · 기타(분류 안 됨) {etc}통" if etc else ""), "ok")
    return result


def load_today(rules=None):
    p = os.path.join(save_root(rules or load_rules()), "today.json")
    if not os.path.isfile(p):
        return None
    with open(p, encoding="utf-8") as f:
        return json.load(f)


# ---------------------------------------------------------------- 오늘할일.html (프로그램 없이도 열어 볼 수 있는 한 장)
def write_html(r, path):
    e = htmlmod.escape
    label = {t["key"]: t["label"] for t in r["types"]}
    chips = " ".join(f'<span class="c">{e(t["label"])} <b>{t["count"]}</b></span>' for t in r["types"] if t["count"])
    rows = []
    for m in r["mails"]:
        fl = "<br>".join(f'<a href="{e(f["id"])}">{e(f["name"])}</a>' for f in m["files"])
        rows.append(f'<tr><td>{e(m["received"][5:])}</td><td>{e(label.get(m["type"], ""))}</td><td>{e(m["vendor"])}</td><td>{e(m["subject"])}</td><td>{fl}</td></tr>')
    fu = "".join(f'<tr><td>{e(x["sent"][5:])}</td><td>{x["age_workdays"]}일</td><td>{e(x["to"])}</td><td>{e(x["subject"])}</td></tr>' for x in r["followups"])
    miss = ", ".join(e(v["name"]) for v in r["statements"]["missing"]) or "없음"
    doc = f"""<!doctype html><html lang="ko"><head><meta charset="utf-8"><title>오늘 할 일 {e(r['generated'][:10])}</title>
<style>body{{font:14px/1.5 'Malgun Gothic',sans-serif;margin:20px;color:#222}}h1{{font-size:20px}}h2{{font-size:16px;margin-top:22px}}
.c{{display:inline-block;background:#eef3fa;border:1px solid #c3d0de;border-radius:12px;padding:2px 10px;margin:2px}}
table{{border-collapse:collapse;width:100%}}td,th{{border:1px solid #d5dde8;padding:4px 6px;text-align:left;vertical-align:top}}th{{background:#f3f6fa}}</style></head><body>
<h1>🌅 오늘 할 일 · {e(r['generated'])}</h1>
<p>{e(r['since'])} 이후 받은 메일 {len(r['mails'])}통 · 첨부 저장 {r['saved']}개 · <a href="{PAGES}today.html">화면으로 보기(파일 바로 넣기)</a></p>
<p>{chips}</p>
<h2>📄 {e(r['statements'].get('word', '금일'))} 거래명세서 아직 안 온 업체</h2><p>{miss}</p>
<h2>⏳ 답이 안 온 요청 ({len(r['followups'])}건)</h2><table><tr><th>보낸 날</th><th>지남</th><th>받는 사람</th><th>제목</th></tr>{fu or '<tr><td colspan=4>없음</td></tr>'}</table>
<h2>📧 받은 메일</h2><table><tr><th>받은 때</th><th>종류</th><th>업체</th><th>제목</th><th>저장한 첨부</th></tr>{''.join(rows)}</table>
</body></html>"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(doc)


# ---------------------------------------------------------------- Outlook (클래식, COM)
class OutlookSource:
    """클래식 Outlook에서 읽기만. 첨부 저장과 초안 저장 외에는 아무것도 바꾸지 않는다."""

    def __init__(self):
        from outlook_bridge import _outlook
        self.app = _outlook()
        self.ns = self.app.GetNamespace("MAPI")
        self._items = {}

    def me(self):
        try:
            u = self.ns.CurrentUser.AddressEntry
            ex = u.GetExchangeUser()
            return (ex.PrimarySmtpAddress if ex else u.Address) or ""
        except Exception:
            return ""

    @staticmethod
    def _smtp_sender(it):
        try:
            if (it.SenderEmailType or "") == "EX":
                ex = it.Sender.GetExchangeUser()
                if ex and ex.PrimarySmtpAddress:
                    return ex.PrimarySmtpAddress
        except Exception:
            pass
        return it.SenderEmailAddress or ""

    @staticmethod
    def _rcpts(it):
        from learn_from_outlook import smtp_of
        to, cc, names = [], [], []
        try:
            for r in it.Recipients:
                a = smtp_of(r)
                (to if r.Type == 1 else cc).append(a)
                if r.Type == 1:
                    names.append(r.Name or a)
        except Exception:
            pass
        return to, cc, names

    def _read(self, folder_id, since, with_rcpt, detail_since=None):
        from outlook_bridge import _folders, _naive
        root = self.ns.GetDefaultFolder(folder_id)
        out = []
        for fd in (_folders(root) if folder_id == 6 else [root]):
            try:
                items = fd.Items
                items.Sort("[ReceivedTime]" if folder_id == 6 else "[SentOn]", True)
            except Exception:
                continue
            it = items.GetFirst()
            while it is not None:
                try:
                    if getattr(it, "Class", 0) == 43:
                        t = _naive(it.ReceivedTime if folder_id == 6 else it.SentOn)
                        if t < since:
                            break
                        detail = detail_since is None or t >= detail_since   # 회신 확인용 옛 메일은 본문·첨부를 읽지 않음(빠르게)
                        m = {"entry_id": it.EntryID, "conv_id": getattr(it, "ConversationID", "") or "",
                             "subject": it.Subject or "", "sender_name": it.SenderName or "",
                             "sender_addr": self._smtp_sender(it), "received": t,
                             "body": (it.Body or "")[:4000] if detail else "", "attachments": []}
                        for i in (range(1, it.Attachments.Count + 1) if detail else []):
                            a = it.Attachments.Item(i)
                            m["attachments"].append({"index": i, "name": a.FileName or f"첨부{i}", "size": a.Size or 0})
                        if with_rcpt:
                            m["to"], m["cc"], m["to_names"] = self._rcpts(it)
                        if detail:
                            self._items[it.EntryID] = it
                        out.append(m)
                except Exception:
                    pass
                it = items.GetNext()
        return out

    def inbox(self, since, detail_since=None):
        return self._read(6, since, False, detail_since)       # olFolderInbox (하위 폴더 포함)

    def sent(self, since):
        return self._read(5, since, True)        # olFolderSentMail

    def save_attachment(self, mail, att, path):
        self._items[mail["entry_id"]].Attachments.Item(att["index"]).SaveAsFile(path)

    @staticmethod
    def _text_html(text):
        return "".join(f'<p style="margin:0">{htmlmod.escape(l) or "&nbsp;"}</p>' for l in text.split("\n"))

    def reply_draft(self, mail, text):
        it = self._items.get(mail["entry_id"]) or self.ns.GetItemFromID(mail["entry_id"])
        r = it.ReplyAll()
        try:
            _ = r.GetInspector   # 창은 뜨지 않음. 회신 서명이 들어온다
        except Exception:
            pass
        body = r.HTMLBody or ""
        add = self._text_html(text)
        if re.search(r"<body[^>]*>", body, re.I):
            r.HTMLBody = re.sub(r"(<body[^>]*>)", lambda g: g.group(1) + add, body, count=1, flags=re.I)
        else:
            r.HTMLBody = add + body
        r.Save()
        try:
            r.Close(0)
        except Exception:
            pass

    def update_reply_draft(self, mail, old_text, text):
        """같은 대화의 임시 보관함 초안 중 old_text(아침에 만든 "Received. Thanks.")가 든 것을 찾아 text로 바꾼다. 찾으면 True"""
        it = self._items.get(mail["entry_id"]) or self.ns.GetItemFromID(mail["entry_id"])
        conv = getattr(it, "ConversationID", "") or ""
        drafts = self.ns.GetDefaultFolder(16).Items      # olFolderDrafts
        for d in list(drafts)[-200:]:
            try:
                if conv and (getattr(d, "ConversationID", "") or "") != conv:
                    continue
                body = d.HTMLBody or ""
                old = self._text_html(old_text)
                if old not in body:
                    continue
                d.HTMLBody = body.replace(old, self._text_html(text), 1)
                d.Save()
                return True
            except Exception:
                continue
        return False

    def new_draft(self, to, subject, text):
        from outlook_bridge import save_drafts
        res = save_drafts([{"to": to, "cc": [], "subject": subject, "html": self._text_html(text), "html_has_sig": False}])
        if not res or not res[0]["ok"]:
            raise RuntimeError(res[0].get("error") if res else "초안 저장 실패")


def followup_drafts(keys, rules=None, source=None, log=_print):
    """today.html 에서 고른 '답 안 온 요청'마다 원래 보낸 메일에 전체 회신 초안(재요청)을 만든다."""
    rules = rules or load_rules()
    fu = rules.get("followup", {})
    src = source or make_source()
    done = []
    for k in keys:
        try:
            m = {"entry_id": k["key"], "subject": k.get("subject", "")}
            lang = k.get("lang") or ("ko" if re.search(r"[가-힣]", k.get("subject", "")) else "en")
            src.reply_draft(m, fu.get("body_ko" if lang == "ko" else "body_en", ""))
            done.append({"subject": k.get("subject", ""), "ok": True})
        except Exception as e:
            done.append({"subject": k.get("subject", ""), "ok": False, "error": str(e)})
    log(f"[재요청 초안] {sum(1 for d in done if d['ok'])}통을 임시 보관함에 넣었습니다")
    return done


def ship_reply_draft(key, subject, text, rules=None, source=None, log=_print):
    """선적 가능일 회신(ship-reply.html): 아침에 만든 "Received. Thanks." 초안이 있으면 그 초안을 이 글로 바꾸고,
    없으면 원 메일에 전체 회신 초안을 새로 만든다. 보내지는 않는다."""
    rules = rules or load_rules()
    src = source or make_source()
    m = {"entry_id": key, "subject": subject or ""}
    if not key:
        raise RuntimeError("회신할 메일을 찾지 못했습니다. 아침 메일 정리를 다시 한 뒤 메일을 고르세요.")
    old = rules.get("new_po_reply", "Received. Thanks.")
    updated = False
    try:
        updated = src.update_reply_draft(m, old, text)
    except Exception as e:
        log(f"  ⚠ 기존 초안 찾기 실패: {e}", "warn")
    if not updated:
        src.reply_draft(m, text)
    log(f"[선적 가능일 회신] {'기존 초안에 채움' if updated else '새 회신 초안'}: {subject}")
    return {"updated": updated}


# ---------------------------------------------------------------- 테스트·미리보기용 (Outlook 없이)
class FakeSource:
    """JSON 파일의 메일로 흉내 낸다 (tests/inbox_fixture.json). 초안은 self.drafts 에 쌓는다."""

    def __init__(self, path):
        import base64
        with open(path, encoding="utf-8") as f:
            d = json.load(f)
        self._me = d.get("me", "")
        conv = lambda m: {**m, "received": dt.datetime.fromisoformat(m["received"]),
                          "attachments": [{**a, "index": i + 1, "size": a.get("size") or len(base64.b64decode(a.get("b64", "")))} for i, a in enumerate(m.get("attachments") or [])]}
        self._in = [conv(m) for m in d.get("inbox", [])]
        self._sent = [conv(m) for m in d.get("sent", [])]
        self.drafts = []

    def me(self):
        return self._me

    def inbox(self, since, detail_since=None):
        return [m for m in self._in if m["received"] >= since]

    def sent(self, since):
        return [m for m in self._sent if m["received"] >= since]

    def save_attachment(self, mail, att, path):
        import base64
        with open(path, "wb") as f:
            f.write(base64.b64decode(att.get("b64", "")))

    def reply_draft(self, mail, text):
        self.drafts.append({"reply_to": mail.get("entry_id"), "text": text})

    def update_reply_draft(self, mail, old_text, text):
        for d in self.drafts:
            if d.get("reply_to") == mail.get("entry_id") and old_text in d.get("text", ""):
                d["text"] = d["text"].replace(old_text, text, 1)
                return True
        return False

    def new_draft(self, to, subject, text):
        self.drafts.append({"to": to, "subject": subject, "text": text})


def make_source():
    fake = os.environ.get("INBOX_FAKE")
    return FakeSource(fake) if fake else OutlookSource()


def main():
    ap = argparse.ArgumentParser(description="아침 메일 정리 + 답 안 온 요청 추적 (메일은 보내지 않음)")
    ap.add_argument("--days", type=int, help="최근 N일 받은 메일 (기본: 지난번 정리 뒤로)")
    ap.add_argument("--drafts", action="store_true", help="정형 회신(NEW PO 수신 확인, 거래명세서 요청) 초안 만들기")
    ap.add_argument("--dry-run", action="store_true", help="저장·초안 없이 분류 결과 CSV만")
    ap.add_argument("--rules", help="규칙 파일 (기본 inbox_rules.local.json → inbox_rules.json)")
    ap.add_argument("--open", action="store_true", help="끝나면 오늘할일.html 열기")
    a = ap.parse_args()
    rules = load_rules(a.rules)
    r = run(make_source(), rules, days=a.days, make_drafts=a.drafts, dry_run=a.dry_run)
    if a.open and not a.dry_run and sys.platform.startswith("win"):
        os.startfile(os.path.join(r["root"], "오늘할일.html"))


if __name__ == "__main__":
    main()
