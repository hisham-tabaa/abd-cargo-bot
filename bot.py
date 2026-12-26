"""Telegram front end for track.py, run on a schedule by GitHub Actions.

  python bot.py poll   read new messages and queue jobs (standard library only)
  python bot.py work   do the queued jobs and send the answers
  python bot.py check  run the workbook without Telegram

The repository is public: logs must never contain container numbers, dates or messages.

Only chats that opened the bot with the START_CODE link get an answer.
"""
import contextlib, io, json, os, re, sys, urllib.error, urllib.request, uuid
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
STATE, BOOK, INBOX = DATA / "state.json", DATA / "shipments.xlsx", DATA / "inbox.xlsx"
TOKEN, CODE = os.environ.get("TELEGRAM_TOKEN", ""), os.environ.get("START_CODE", "")
DAILY_HOUR = 8
HELP = ("ابعتلي ملف الإكسل، وبرجعلك ياه مكمل. وكل يوم الصبح ببعتلك نسخة محدّثة.\n\n"
        "• حاوية وحدة: اكتب رقمها مع الخط، متل: COSU1234567 COSCO\n"
        "• تحديث هلق: /now\n\n"
        "الرد مو فوري: بفحص الرسائل كل ربع ساعة تقريباً، والبحث بياخد كم دقيقة.")


def load():
    base = {"chats": [], "offset": 0, "daily": "", "jobs": []}
    return {**base, **json.loads(STATE.read_text(encoding="utf-8"))} if STATE.exists() else base


def save(state):
    STATE.write_text(json.dumps(state, ensure_ascii=False, indent=1), encoding="utf-8")


def api(method, fields=None, file=None):
    fields = {k: str(v) for k, v in (fields or {}).items()}
    mark = uuid.uuid4().hex
    body = b"".join(f'--{mark}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode() for k, v in fields.items())
    if file:
        name, content = file
        body += (f'--{mark}\r\nContent-Disposition: form-data; name="document"; filename="{name}"\r\n'
                 "Content-Type: application/octet-stream\r\n\r\n").encode() + content + b"\r\n"
    body += f"--{mark}--\r\n".encode()
    req = urllib.request.Request(f"https://api.telegram.org/bot{TOKEN}/{method}", body,
                                 {"Content-Type": f"multipart/form-data; boundary={mark}"})
    try:
        with urllib.request.urlopen(req, timeout=60) as f:
            return json.load(f)["result"]
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"Telegram {method}: {e.code}") from None


def say(chat, text):
    try:
        api("sendMessage", {"chat_id": chat, "text": text[:4000]})
    except RuntimeError as e:  # e.g. the person blocked the bot; others must still get theirs
        print(e)


def handle(state, msg):
    chat, text = msg["chat"]["id"], (msg.get("text") or "").strip()
    if text.startswith("/start"):
        if CODE and text.split()[-1] == CODE and chat not in state["chats"]:
            state["chats"].append(chat)
    if chat not in state["chats"]:
        return say(chat, "هالبوت خاص. افتحه من الرابط اللي وصلك.")
    doc = msg.get("document")
    if doc:
        if not doc.get("file_name", "").lower().endswith(".xlsx") or doc.get("file_size", 0) > 5_000_000:
            return say(chat, "بدي ملف إكسل بصيغة xlsx وأصغر من 5 ميغا.")
        path = api("getFile", {"file_id": doc["file_id"]})["file_path"]
        with urllib.request.urlopen(f"https://api.telegram.org/file/bot{TOKEN}/{path}", timeout=60) as f:
            INBOX.write_bytes(f.read())
        state["jobs"] = [j for j in state["jobs"] if j["type"] != "file"] + [{"type": "file", "chat": chat}]
        return say(chat, "وصل الملف، عم اشتغل عليه. بياخد كم دقيقة.")
    m = re.fullmatch(r"([A-Za-z]{4}\d{7})(?:\s+([A-Za-z]+))?", text)
    if m:
        state["jobs"].append({"type": "one", "chat": chat, "container": m[1].upper(), "line": (m[2] or "").upper()})
        return say(chat, f"عم دوّر على {m[1].upper()}.")
    if text == "/now":
        state["jobs"].append({"type": "now", "chat": chat})
        return say(chat, "عم حدّث الشحنات.")
    say(chat, HELP)


def poll():
    state = load()
    if TOKEN:
        for u in api("getUpdates", {"offset": state["offset"], "timeout": 0, "allowed_updates": '["message"]'}):
            state["offset"] = u["update_id"] + 1
            if "message" in u:
                handle(state, u["message"])
        now = datetime.now()
        if state["chats"] and now.hour >= DAILY_HOUR and state["daily"] != f"{now:%Y-%m-%d}":
            state["jobs"].append({"type": "daily"})
        save(state)
    print("jobs:", [j["type"] for j in state["jobs"]])
    if os.environ.get("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a") as f:
            f.write(f"work={'true' if state['jobs'] else 'false'}\n")


def rows(path):
    from openpyxl import load_workbook
    if not path.exists():
        return {}
    ws = load_workbook(path).worksheets[0]
    return {str(r[3]).strip(): r for r in ws.iter_rows(min_row=2, max_col=9, values_only=True) if r[3]}


def fmt(d):
    return f"{d:%d/%m/%Y}" if hasattr(d, "strftime") else str(d or "غير معروف")


def refresh():
    """Run the workbook; return the finished file and a short text summary."""
    import track
    done = BOOK.with_name(BOOK.stem + " - مكمل.xlsx")
    before = rows(done)
    with contextlib.redirect_stdout(io.StringIO()):
        out = track.run_file(BOOK)
    lines = []
    for key, r in rows(out).items():
        old = before.get(key)
        line = f"{'✅' if r[6] else '❌'} {r[0]} ({r[1]}) – {str(r[4] or '').strip()}\nالوصول: {fmt(r[6])}"
        if old and old[6] and r[6] and old[6] != r[6]:
            line += f"\n⚠️ تغيّر، كان {fmt(old[6])}"
        if "تنبيه" in str(r[8]):
            line += "\n⚠️ في تنبيه، شوف عمود الملاحظات"
        if "آخر تاريخ معروف" in str(r[8]):
            line += "\nℹ️ ما تحدّث اليوم، هاد آخر تاريخ معروف"
        lines.append(line)
    return out, "\n\n".join(lines) + "\n\nتواريخ الوصول تقديرات من شركات الشحن وممكن تتغير."


def check():
    """Per-carrier result only; the reason is printed when there is no date."""
    out, _ = refresh()
    for r in rows(out).values():
        fresh = r[6] and "آخر تاريخ معروف" not in str(r[8])
        print(r[1], "OK" if fresh else "FAILED: " + re.sub(r"[A-Z]{4}\d+|\d{2}/\d{2}/\d{4}", "*", str(r[8])))


def accept_inbox():
    from openpyxl import load_workbook
    try:
        ws = load_workbook(INBOX).worksheets[0]
        good = [1 for r in range(2, ws.max_row + 1) if re.fullmatch(r"[A-Z]{4}\d{7}", str(ws.cell(r, 4).value or "").strip().upper())]
    except Exception:
        good = []
    if good:
        INBOX.replace(BOOK)
    else:
        INBOX.unlink(missing_ok=True)
    return bool(good)


def work():
    import track
    state = load()
    jobs, targets = state["jobs"], []
    for job in jobs:
        if job["type"] == "one":
            r = track.track(job["line"], job["container"])
            say(job["chat"], f"{job['container']}\nالمغادرة: {fmt(r['dep'])}\nالوصول: {fmt(r['arr'])}\n"
                             f"الحالة: {r['status']}\n{r['note']}\nالمصدر: {r['source'] or '-'}")
        elif job["type"] == "file" and not accept_inbox():
            say(job["chat"], "ما لقيت أرقام حاويات بالعمود D. خلّي ترتيب الأعمدة متل الملف الأصلي.")
        elif job["type"] == "daily":
            targets += state["chats"]
        else:
            targets.append(job["chat"])
    if targets:
        out, summary = refresh()
        for chat in dict.fromkeys(targets):
            say(chat, summary)
            try:
                api("sendDocument", {"chat_id": chat}, (f"shipments {datetime.now():%Y-%m-%d}.xlsx", out.read_bytes()))
            except RuntimeError as e:
                print(e)
    if any(j["type"] == "daily" for j in jobs):
        state["daily"] = f"{datetime.now():%Y-%m-%d}"
    state["jobs"] = []
    save(state)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    command = {"poll": poll, "work": work, "check": check}[sys.argv[1]]
    try:
        command()
    except Exception as e:  # the message may quote private data, so log only type and place
        tb = e.__traceback__
        while tb.tb_next:
            tb = tb.tb_next
        print(f"{type(e).__name__} at {Path(tb.tb_frame.f_code.co_filename).name}:{tb.tb_lineno}")
        sys.exit(1)
