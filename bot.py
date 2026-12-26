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
from time import time

HERE = Path(__file__).resolve().parent
DATA = HERE / "data"
STATE, CACHE, BOOK = DATA / "state.json", DATA / "cache.json", DATA / "shipments.xlsx"  # BOOK is only used by check
TOKEN, CODE = os.environ.get("TELEGRAM_TOKEN", ""), os.environ.get("START_CODE", "")
RETRY = [10, 20, 40, 60, 120, 240]  # minutes between searches for missing dates, then every 6 hours
GIVE_UP = 21 * 86400
HELP = ("ابعتلي ملف الشحنات (إكسل)، وبرجعلك ياه مكمل: تاريخ المغادرة والوصول والحالة.\n\n"
        "• الشحنة اللي ما بلاقيها بضل دوّر عليها لحالي، وببعتلك الملف محدّث أول ما لاقي تاريخها.\n"
        "• كل ما يكون عندك ملف جديد ابعته هون، وفيك تبعت أكتر من ملف.\n"
        "• خلّي ترتيب الأعمدة ثابت: رقم الرحلة، خط الملاحة، البوليصة، رقم الحاوية، الوجهة.\n"
        "• لتحديث آخر ملف بعتّه: /now\n"
        "• حاوية وحدة: اكتب رقمها مع الخط، متل: COSU1234567 COSCO\n\n"
        "الرد مو فوري، ممكن ياخد ربع ساعة أو أكتر.")


def load():
    base = {"chats": [], "offset": 0, "jobs": [], "files": []}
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


def book(key):
    return DATA / f"book_{key}.xlsx"


def latest(state, chat):
    return next((f for f in reversed(state["files"]) if f["chat"] == chat), None)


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
        if not latest(state, chat):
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
        queued = {j.get("id") for j in state["jobs"]}
        for f in state["files"]:
            if f["next"] and f["next"] <= time() and f["id"] not in queued:
                state["jobs"].append({"type": "retry", "chat": f["chat"], "id": f["id"]})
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
    return [r for r in ws.iter_rows(min_row=2, max_col=11, values_only=True) if r[3]]


def fmt(d):
    return f"{d:%d/%m/%Y}" if hasattr(d, "strftime") else str(d or "غير معروف")


def load_cache():
    raw = json.loads(CACHE.read_text(encoding="utf-8")) if CACHE.exists() else {}
    return {k: [datetime.fromisoformat(x) if i in (5, 6, 10) and x else x for i, x in enumerate(v)] for k, v in raw.items()}


def save_cache(cache):
    def plain(x):
        return x.isoformat() if hasattr(x, "isoformat") else x
    CACHE.write_text(json.dumps({k: [plain(x) for x in v] for k, v in cache.items()}, ensure_ascii=False), encoding="utf-8")


def searchable(r):
    """A row without a date that may still get one (a wrong number or unknown line never will)."""
    return not r[6] and "مو صحيح" not in str(r[8]) and "غير معروف" not in str(r[8])


def refresh(path, only_missing=False):
    """Run the workbook. Returns the finished file, its rows, a summary and the newly found rows."""
    import track
    cache = load_cache()
    before = {**cache, **{track.clean(r[3]): r for r in rows(path.with_name(path.stem + " - مكمل.xlsx"))}}
    with contextlib.redirect_stdout(io.StringIO()):
        out = track.run_file(path, cache, only_missing)
    table = rows(out)
    for r in table:
        if r[6] and hasattr(r[6], "isoformat") and (not r[5] or hasattr(r[5], "isoformat")):
            cache[track.clean(r[3])] = list(r)
    save_cache(cache)
    lines = [f"جاهز: {sum(1 for r in table if r[6])} من {len(table)} شحنة إلها تاريخ وصول."]
    new = []
    for r in table:
        old = before.get(track.clean(r[3]))
        line = f"{'✅' if r[6] else '❌'} {r[0]} ({r[1]}) – {str(r[4] or '').strip()}\nالوصول: {fmt(r[6])}"
        if r[6] and not (old and old[6]):
            new.append(line)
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
    missing = sum(map(searchable, table))
    if missing:
        lines.append(f"🔄 رح ضل دوّر على {missing} شحنة لحالي، وببعتلك الملف محدّث أول ما لاقي شي.")
    lines.append("تواريخ الوصول تقديرات من شركات الشحن وممكن تتغير.")
    return out, table, "\n\n".join(lines), new


def check():
    """Per-carrier result only; the reason is printed when there is no date."""
    for r in refresh(BOOK)[1]:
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


def answer(state, f, retry=False):
    """Process one uploaded file, reply, and plan the next search if dates are still missing."""
    out, table, summary, new = refresh(book(f["id"]), only_missing=retry)
    missing = sum(map(searchable, table))
    if retry and new:
        left = f"باقي {missing} شحنة، وعم كمّل دوّر." if missing else "هيك كملت كل الشحنات. 🎉"
        summary = f"لقيت تواريخ جديدة بملف {f['name']}:\n\n" + "\n\n".join(new) + "\n\n" + left
    if not retry or new:
        say(f["chat"], summary)
        try:
            api("sendDocument", {"chat_id": f["chat"]}, (f"{f['name']} - مكمل.xlsx".replace('"', ""), out.read_bytes()))
        except RuntimeError as e:
            print(e)
    f["tries"] = f["tries"] + 1 if retry else 0
    f["next"] = time() + 60 * (RETRY[f["tries"]] if f["tries"] < len(RETRY) else 360) if missing else 0
    if f["next"] and time() - f["since"] > GIVE_UP:
        f["next"] = 0
        say(f["chat"], f"ملف {f['name']}: صرلي 3 أسابيع عم دوّر، ولسا في {missing} شحنة بدون تاريخ. وقفت البحث. لتعيده ابعت الملف من جديد.")


def tidy(state):
    """Forget files that are finished, except the last one of each chat (used by /now)."""
    keep = [f for f in state["files"] if f["next"] or f is latest(state, f["chat"])]
    for f in state["files"]:
        if f not in keep:
            for p in DATA.glob(f"book_{f['id']}*.xlsx"):
                p.unlink()
    state["files"] = keep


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
        elif job["type"] == "file":
            if accept(DATA / f"inbox_{job['id']}.xlsx", book(job["id"])):
                state["files"] = [f for f in state["files"] if f["id"] != job["id"]]
                state["files"].append({"id": job["id"], "chat": chat, "name": job["name"], "since": time(), "tries": 0, "next": 0})
                answer(state, state["files"][-1])
            else:
                say(chat, "ما لقيت أرقام حاويات بالعمود D. خلّي ترتيب الأعمدة: رقم الرحلة، خط الملاحة، البوليصة، رقم الحاوية، الوجهة.")
        else:
            f = latest(state, chat) if job["type"] == "now" else next((f for f in state["files"] if f["id"] == job["id"]), None)
            if f:
                answer(state, f, retry=job["type"] == "retry")
        state["jobs"].pop(0)
        tidy(state)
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
