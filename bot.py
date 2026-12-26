"""Telegram front end for track.py, run on a schedule by GitHub Actions.

  python bot.py poll   read new messages and queue jobs (standard library only)
  python bot.py work   do the queued jobs and send the answers
  python bot.py check  run the workbook without Telegram

The repository is public: logs must never contain container numbers, dates or messages.

Only chats that opened the bot with the START_CODE link get an answer.
"""
import contextlib, io, json, os, re, sys, urllib.error, urllib.request, uuid
from pathlib import Path

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
STATE, BOOK = DATA / "state.json", DATA / "shipments.xlsx"  # BOOK is only used by check
TOKEN, CODE = os.environ.get("TELEGRAM_TOKEN", ""), os.environ.get("START_CODE", "")
HELP = ("ابعتلي ملف الشحنات (إكسل)، وبرجعلك ياه مكمل: تاريخ المغادرة والوصول والحالة.\n\n"
        "• كل ما يكون عندك ملف جديد ابعته هون، وفيك تبعت أكتر من ملف.\n"
        "• خلّي ترتيب الأعمدة ثابت: رقم الرحلة، خط الملاحة، البوليصة، رقم الحاوية، الوجهة.\n"
        "• لتحديث آخر ملف بعتّه: /now\n"
        "• حاوية وحدة: اكتب رقمها مع الخط، متل: COSU1234567 COSCO\n\n"
        "الرد مو فوري، ممكن ياخد ربع ساعة أو أكتر.")


def load():
    base = {"chats": [], "offset": 0, "jobs": []}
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
        while text:
            cut = len(text) if len(text) <= 4000 else text.rfind("\n", 0, 4000)
            cut = cut if cut > 0 else 4000
            api("sendMessage", {"chat_id": chat, "text": text[:cut]})
            text = text[cut:].strip()
    except RuntimeError as e:  # e.g. the person blocked the bot; others must still get theirs
        print(e)


def book(chat):
    return DATA / f"book_{chat}.xlsx"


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
            (DATA / f"inbox_{doc['file_unique_id']}.xlsx").write_bytes(f.read())
        state["jobs"].append({"type": "file", "chat": chat, "id": doc["file_unique_id"], "name": Path(doc["file_name"]).stem})
        return say(chat, "وصل الملف، عم اشتغل عليه. بياخد كم دقيقة.")
    m = re.fullmatch(r"([A-Za-z]{4}\d{7})(?:\s+([A-Za-z]+))?", text)
    if m:
        state["jobs"].append({"type": "one", "chat": chat, "container": m[1].upper(), "line": (m[2] or "").upper()})
        return say(chat, f"عم دوّر على {m[1].upper()}.")
    if text == "/now":
        if not book(chat).exists():
            return say(chat, "ما عندي ملف منك لسا. ابعتلي ملف الإكسل أول.")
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
        save(state)
    print("jobs:", [j["type"] for j in state["jobs"]])
    if os.environ.get("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a") as f:
            f.write(f"work={'true' if state['jobs'] else 'false'}\n")


def rows(path):
    from openpyxl import load_workbook
    if not path.exists():
        return []
    ws = load_workbook(path).worksheets[0]
    return [r for r in ws.iter_rows(min_row=2, max_col=9, values_only=True) if r[3]]


def fmt(d):
    return f"{d:%d/%m/%Y}" if hasattr(d, "strftime") else str(d or "غير معروف")


def refresh(path):
    """Run the workbook; return the finished file and a short text summary."""
    import track
    done = path.with_name(path.stem + " - مكمل.xlsx")
    before = {str(r[3]).strip(): r for r in rows(done)}
    with contextlib.redirect_stdout(io.StringIO()):
        out = track.run_file(path)
    table = rows(out)
    lines = [f"جاهز: {sum(1 for r in table if r[6])} من {len(table)} شحنة إلها تاريخ وصول."]
    for r in table:
        old = before.get(str(r[3]).strip())
        line = f"{'✅' if r[6] else '❌'} {r[0]} ({r[1]}) – {str(r[4] or '').strip()}\nالوصول: {fmt(r[6])}"
        if old and old[6] and r[6] and old[6] != r[6]:
            line += f"\n⚠️ تغيّر، كان {fmt(old[6])}"
        if "تنبيه" in str(r[8]):
            line += "\n⚠️ في تنبيه، شوف عمود الملاحظات"
        if "آخر تاريخ معروف" in str(r[8]):
            line += "\nℹ️ ما تحدّث هالمرة، هاد آخر تاريخ معروف"
        elif len(table) > 15 and r[6] and "\n⚠️" not in line:
            continue  # long file: list only what needs attention
        elif not r[6]:
            line += f"\nالسبب: {r[8]}"
        lines.append(line)
    if any("لسا" in str(r[8]) and not r[6] for r in table):
        lines.append("⏳ في شحنات لسا عم تنفحص. ابعت /now بعد نص ساعة تقريباً.")
    return out, "\n\n".join(lines) + "\n\nتواريخ الوصول تقديرات من شركات الشحن وممكن تتغير."


def check():
    """Per-carrier result only; the reason is printed when there is no date."""
    out, _ = refresh(BOOK)
    for r in rows(out):
        fresh = r[6] and "آخر تاريخ معروف" not in str(r[8])
        print(r[1], "OK" if fresh else "FAILED: " + re.sub(r"[A-Z]{4}\d+|\d{2}/\d{2}/\d{4}", "*", str(r[8])))


def accept(inbox, target):
    """Make the uploaded file the chat's current workbook if column D holds container numbers."""
    from openpyxl import load_workbook
    try:
        ws = load_workbook(inbox).worksheets[0]
        good = any(re.fullmatch(r"[A-Z]{4}\d{7}", re.sub(r"\s", "", str(ws.cell(r, 4).value or "")).upper())
                   for r in range(2, ws.max_row + 1))
    except Exception:
        good = False
    if good:
        inbox.replace(target)
    else:
        inbox.unlink(missing_ok=True)
    return good


def work():
    import track
    state = load()
    while state["jobs"]:
        job = state["jobs"][0]
        chat = job["chat"]
        if job["type"] == "one":
            with contextlib.redirect_stdout(io.StringIO()):
                r = track.track(job["line"], job["container"])
            say(chat, f"{job['container']}\nالمغادرة: {fmt(r['dep'])}\nالوصول: {fmt(r['arr'])}\n"
                      f"الحالة: {r['status']}\n{r['note']}\nالمصدر: {r['source'] or '-'}")
        elif job["type"] == "file" and not accept(DATA / f"inbox_{job['id']}.xlsx", book(chat)):
            say(chat, "ما لقيت أرقام حاويات بالعمود D. خلّي ترتيب الأعمدة: رقم الرحلة، خط الملاحة، البوليصة، رقم الحاوية، الوجهة.")
        else:
            if job["type"] == "file":
                state.setdefault("names", {})[str(chat)] = job["name"]
            out, summary = refresh(book(chat))
            say(chat, summary)
            name = state.get("names", {}).get(str(chat), "shipments")
            try:
                api("sendDocument", {"chat_id": chat}, (f"{name} - مكمل.xlsx".replace('"', ""), out.read_bytes()))
            except RuntimeError as e:
                print(e)
        state["jobs"].pop(0)
        save(state)  # after each job, so a later failure never repeats an answer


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
