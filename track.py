"""Fill departure / arrival / status in the shipments workbook from the carriers' own sites.

  python track.py                         -> reads "shipments tracking.xlsx"
  python track.py other.xlsx
  python track.py ABCU1234567 [COSCO]     -> one container, printed on screen

A date is written only if the lookup by container and the lookup by B/L agree.
Sites that refuse automated browsers are reported as such, not worked around.
"""
import html, json, os, re, sys, urllib.error, urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, PatternFill
from playwright.sync_api import sync_playwright

ACTUAL, EST, SCHED = "فعلي", "متوقع", "حسب جدول الخط"
HERE = Path(__file__).resolve().parent
MANUAL = {
    "CMA": "https://www.cma-cgm.com/ebusiness/tracking",
    "ESL": "https://www.emiratesline.com/track/",
    "OOCL": "https://www.oocl.com/",
}
TRAQO = {"CMA": "CMDU", "ESL": "ESPU", "OOCL": "OOLU"}
SAFECUBE = {**TRAQO, "WHL": "WHLC"}
ALIAS = {"OOLU": "OOCL", "CMACGM": "CMA", "CMDU": "CMA", "EVERGREEN": "EMC", "EGLV": "EMC", "WANHAI": "WHL", "WHLC": "WHL",
         "EMIRATES": "ESL", "ESPU": "ESL", "COSU": "COSCO", "COSCOSHIPPING": "COSCO", "PCIU": "PIL", "ONEY": "ONE"}
PREFIX = {"ECMU": "CMA", "CMAU": "CMA", "ESDU": "ESL", "ESPU": "ESL", "OOLU": "OOCL", "OOCU": "OOCL", "WHSU": "WHL", "WHLU": "WHL",
          "EMCU": "EMC", "EISU": "EMC", "EGHU": "EMC", "ONEU": "ONE", "PCIU": "PIL", "CSNU": "COSCO", "COSU": "COSCO"}
PORTS = {"بيروت": ("BEIRUT",), "عقبة": ("AQABA", "JOAQJ"), "العقبة": ("AQABA", "JOAQJ"),
         "لاذقية": ("LATTAKIA", "LATAKIA", "SYLTK"), "اللاذقية": ("LATTAKIA", "LATAKIA", "SYLTK")}


class NotFound(Exception):
    pass


def day(s, fmt):
    return datetime.strptime(s, fmt).date()


def text(page):
    return " ".join(page.inner_text("body").split())


def wait_text(page, pattern, seconds=30):
    for _ in range(seconds):
        t = text(page)
        if re.search(pattern, t):
            return t
        page.wait_for_timeout(1000)
    raise NotFound("الموقع ما رجّع نتيجة لهذا الرقم")


def goto(page, url):
    resp = page.goto(url, wait_until="commit", timeout=40000)
    if resp and resp.status in (401, 403, 429):
        raise NotFound(f"الموقع رفض الدخول الآلي ({resp.status})")


def emc(page, number, is_bl):
    goto(page, "https://ct.shipmentlink.com/servlet/TDB1_CargoTracking.do")
    page.wait_for_selector("#s_cntr", state="attached")
    page.wait_for_timeout(1500)
    page.evaluate("id => document.querySelector(id).click()", "#s_bl" if is_bl else "#s_cntr")
    page.fill("input#NO", re.sub(r"^EGLV", "", number))
    page.press("input#NO", "Enter")
    t = wait_text(page, r"Estimated Date of Arrival[^:]*: [A-Z]{3}-")
    arr = day(re.search(r"Estimated Date of Arrival[^:]*: (\w{3}-\d\d-\d{4})", t)[1], "%b-%d-%Y")
    out = {"arr": arr, "arr_kind": EST, "text": t, "dep": None, "pod": None}
    m = re.search(r"Vessel Voyage on B/L (.+?) \(", t)
    out["vessel"] = m and m[1]
    if is_bl:
        m = re.search(r"On Board Date (\w{3}-\d\d-\d{4})", t)
        # The carrier publishes the on-board (loading) date, not a sailing timestamp.
        out["dep"], out["dep_kind"] = m and day(m[1], "%b-%d-%Y"), "تاريخ التحميل على السفينة"
        m = re.search(r"Port of Discharge (.+?) Measurement", t)
        out["pod"] = m and m[1]
        m = re.search(r"VGM Current Status Date \w+ .*?KGS (.+?) (\w{3}-\d\d-\d{4})", t)
        out["status"] = m and f"{m[1]} – {m[2]}"
    else:
        m = re.search(r"(\w{3}-\d\d-\d{4}) Loaded \(FCL\) on vessel", t)
        out["dep"], out["dep_kind"] = m and day(m[1], "%b-%d-%Y"), "تاريخ التحميل على السفينة"
        m = re.search(r"40'.*?\) (\w{3}-\d\d-\d{4}) (.+?\([A-Z]{2}\))|20'.*?\) (\w{3}-\d\d-\d{4}) (.+?\([A-Z]{2}\))", t)
        if m:
            out["status"] = f"{m[2] or m[4]} – {m[1] or m[3]}"
    return out


def cosco(page, number, is_bl):
    number = re.sub(r"^COSU", "", number) if is_bl else number
    kind = "BILLOFLADING" if is_bl else "CONTAINER"
    goto(page, f"https://elines.coscoshipping.com/scct/public/ct/base?lang=en&trackingType={kind}&number={number}")
    page.wait_for_selector('button:has-text("Search")', timeout=40000)
    page.wait_for_timeout(2000)
    box = page.locator("input[type=text]:visible, textarea:visible").last
    if box.input_value() != number:
        box.fill(number)
    page.locator('button:has-text("Search")').last.click()
    d = r"(\d{4}-\d\d-\d\d) [\d:]{8}"
    if is_bl:
        t = wait_text(page, rf"(ETA|ATA) {d}.*Container#.*\b[A-Z]{{4}}\d{{7}}\b.*Schedule Detail.*(Expected|Actual)", 90)
        dep, arr = re.search(rf"(ATD|ETD) {d}", t), re.search(rf"(ATA|ETA) {d}", t)
        pod = re.search(r"POD : (.+?) POR :", t)
        st = re.search(r"Latest Status (.+?) Happened in (.+?), " + d, t)
        ves = re.search(r"Arrival Date (.+?) Expected", t)
        return {"text": t, "dep": dep and day(dep[2], "%Y-%m-%d"), "dep_kind": ACTUAL if dep and dep[1] == "ATD" else EST,
                "arr": day(arr[2], "%Y-%m-%d"), "arr_kind": ACTUAL if arr[1] == "ATA" else EST,
                "pod": pod and pod[1], "status": st and f"{st[1]} – {st[2]} – {st[3]}", "vessel": ves and ves[1]}
    t = wait_text(page, rf"{d} Last Pod (Eta|Ata)", 90)
    arr = re.search(rf"{d} Last Pod (Eta|Ata)", t)
    dep = re.search(rf"Vessel departure from First POL {d}", t)
    st = re.search(rf"Transport Mode (.+?) {d}", t)
    return {"text": t, "dep": dep and day(dep[1], "%Y-%m-%d"), "dep_kind": ACTUAL,
            "arr": day(arr[1], "%Y-%m-%d"), "arr_kind": ACTUAL if arr[2] == "Ata" else EST,
            "pod": None, "status": st and f"{st[1]} – {st[2]}"}


def pil(page, number, is_bl):
    found = []

    def grab(r):
        if "trackntrace-containertnt.php" in r.url and number in r.url:
            try:
                found.append(r.json())
            except Exception:
                pass
    page.on("response", grab)
    goto(page, "https://www.pilship.com/digital-solutions/?tab=customer&id=track-trace&label=containerTandT&module="
         + ("TrackTraceBL" if is_bl else "TrackContStatus") + "&refNo=" + number)
    page.wait_for_selector("#refNo", state="attached", timeout=40000)
    for i in range(35):
        if found:
            break
        if i == 12:  # the page normally searches by itself from the URL
            page.evaluate("document.querySelector('#containerTTSearchDetail').click()")
        page.wait_for_timeout(1000)
    if not found or not found[-1].get("success"):
        raise NotFound("الموقع ما رجّع نتيجة لهذا الرقم")
    raw = found[-1]["data"]

    def cells(row):
        return [re.sub(r"\s+", " ", html.unescape(re.sub("<[^>]+>", " ", c))).strip()
                for c in re.findall(r"<td.*?>(.*?)</td>", row, re.S)]
    legs = [cells(r) for r in re.findall(r'<tr class="resultrow">(.*?)</tr>', raw, re.S)]
    date = r"\d\d-\w{3}-\d{4}"
    dep = re.findall(date, legs[0][0])[-1]
    arr = re.findall(date, legs[-1][3])[-1]
    events = [c for c in map(cells, re.findall(r"<tr.*?</tr>", raw, re.S)) if len(c) == 5 and re.search(date, c[2])]
    done = [e for e in events if not e[2].startswith("*")]
    out = {"text": raw, "dep": day(dep, "%d-%b-%Y"), "dep_kind": SCHED, "arr": day(arr, "%d-%b-%Y"), "arr_kind": EST,
           "pod": re.sub(date, "", legs[-1][3]).strip(), "vessel": legs[0][2],
           "status": f"{done[-1][3]} – {done[-1][4]} – {done[-1][2]}" if done else None}
    for e in events:
        if "Discharge" in e[3]:
            other = day(re.search(date, e[2])[0], "%d-%b-%Y")
            if other != out["arr"]:
                out["warn"] = f"موقع PIL نفسه فيه تاريخ ثاني: تفريغ الحاوية بتاريخ {other:%d/%m/%Y}"
    return out


def one(page, number, is_bl):
    number = re.sub(r"^ONEY", "", number)
    found = []

    def grab(r):
        if r.url.endswith("/track-and-trace/search"):
            try:
                found.extend(r.json().get("data") or [])
            except Exception:
                pass
    page.on("response", grab)
    goto(page, "https://ecomm.one-line.com/one-ecom/manage-shipment/cargo-tracking?trakNoParam=" + number)
    for i in range(45):
        if found:
            break
        if i in (15, 28):
            page.evaluate("document.querySelector('#cargo-tracking-search-btn')?.click()")
        page.wait_for_timeout(1000)
    if not found:
        raise NotFound("الموقع ما رجّع نتيجة لهذا الرقم")
    d = found[0]
    ev = {e["matrixId"]: e for e in d["cargoEvents"]}

    def pick(code):
        e = ev.get(code)
        return (day(e["localPortDate"][:10], "%Y-%m-%d"), ACTUAL if e["trigger"] == "ACTUAL" else EST) if e and e.get("localPortDate") else (None, None)
    (dep, dk), (arr, ak) = pick("E061"), pick("E089")
    last = d["latestEvent"]
    return {"text": f'{d["containerNo"]} {d["bookingNo"]}', "dep": dep, "dep_kind": dk, "arr": arr, "arr_kind": ak,
            "pod": d["pod"]["locationName"], "vessel": (d.get("vesselVoyage") or {}).get("vesselName", "") + " (الرحلة الحالية/التالية)",
            "status": f'{last["eventName"]} – {last["locationName"]} – {last["date"][:10]}'}


SITES = {"EMC": (emc, "shipmentlink.com"), "COSCO": (cosco, "elines.coscoshipping.com"),
         "PIL": (pil, "pilship.com"), "ONE": (one, "one-line.com")}


def gocomet(container):
    """Wan Hai via GoComet's free tool. One tracking per container, then its saved id is
    re-read on later runs. The saved browser state keeps GoComet's own free limit in force."""
    folder = HERE / "data"
    folder.mkdir(exist_ok=True)
    store, session = folder / "gocomet_ids.json", folder / "gocomet_session.json"
    ids = json.loads(store.read_text()) if store.exists() else {}
    if container not in ids:
        if "gocomet" in LIMIT:
            raise NotFound("خلص الحد المجاني بـ GoComet")
        made = []

        def grab(resp):
            if resp.request.method == "POST" and "/public/trackings" in resp.url and resp.ok:
                made.append(resp.json()["id"])
        with sync_playwright() as p:
            browser = p.chromium.launch(channel="msedge", headless=True)
            ctx = browser.new_context(storage_state=str(session) if session.exists() else None)
            try:
                page = ctx.new_page()
                page.on("response", grab)
                try:
                    page.goto("https://www.gocomet.com/online-container-tracking", wait_until="load", timeout=30000)
                except Exception:
                    pass  # slow ads/analytics; the form itself is checked below
                page.wait_for_timeout(8000)
                page.locator('input[placeholder^="Enter your Master"]').first.fill(container)
                page.wait_for_timeout(6000)
                button = page.locator('button:has-text("Get ETA")')
                if not button.count():
                    LIMIT.add("gocomet")
                    raise NotFound("خلص الحد المجاني بـ GoComet")
                button.first.click(timeout=8000)
                for _ in range(20):
                    if made:
                        break
                    page.wait_for_timeout(1000)
            finally:
                ctx.storage_state(path=str(session))
                browser.close()
        if not made:
            raise NotFound("GoComet ما قبل الطلب (ممكن خلص الحد المجاني)")
        ids[container] = made[0]
        store.write_text(json.dumps(ids, indent=1))
    with urllib.request.urlopen("https://tracking.gocomet.com/api/v1/public/trackings/" + ids[container], timeout=40) as f:
        d = json.load(f)
    load = next((x for x in d["shiploads"] if x["container_number"] == container), None)
    ev = {e["event_type"]: e for e in load["events"].values()} if load else {}

    def pick(name):
        e = ev.get(name) or {}
        for key, kind in (("actual_date", ACTUAL), ("planned_date", EST)):
            if re.match(r"\d\d/\d\d/\d{4}", e.get(key) or ""):
                return day(e[key][:10], "%d/%m/%Y"), kind
        return None, None
    (dep, dk), (arr, ak) = pick("origin_departure"), pick("arrival")
    if not arr:
        raise NotFound("GoComet لسا عم يعالج الطلب، النتيجة بالتشغيل الجاي")
    ship = ev["arrival"].get("vessel_details") or {}
    return {"dep": dep, "arr": arr, "status": f'{d["status"]} – {ev["origin_departure"].get("location")} → {ev["arrival"].get("location")}',
            "note": f'مصدر طرف ثالث (GoComet) وبرقم الحاوية فقط | المغادرة: {dk} | الوصول: {ak} | السفينة: {ship.get("vessel_name") or "-"} {ship.get("voyage_num") or ""}',
            "source": "gocomet.com", "ok": False}


LIMIT = set()  # services whose free limit was reached during this run: do not ask them again


def traqo(container, line):
    """CMA and ESL through Traqo's official API (free plan: 4 new shipments a month, re-checks free)."""
    if "traqo" in LIMIT:
        raise NotFound("خلص الحد المجاني الشهري بـ Traqo")
    url = f"https://traqocontainer.com/api/v1/container/{container}?sealine={TRAQO[line]}"
    req = urllib.request.Request(url, headers={"Authorization": "Bearer " + re.sub(r"^(Bearer|TRAQO_KEY)[\s=:]+|[\s\"']", "", os.environ["TRAQO_KEY"].strip(), flags=re.I), "User-Agent": "shipment-tracker"})
    try:
        with urllib.request.urlopen(req, timeout=75) as f:
            d = json.load(f).get("data") or {}
    except urllib.error.HTTPError as e:
        print("Traqo", e.code, e.read()[:300].decode("utf-8", "replace"), file=sys.stderr)
        if e.code == 402:
            LIMIT.add("traqo")
        raise NotFound({401: "مفتاح Traqo غلط", 402: "خلص الحد المجاني الشهري بـ Traqo", 403: "لازم تفعيل Developer mode بـ Traqo",
                        404: "Traqo ما لقى الحاوية"}.get(e.code, f"Traqo رجّع خطأ {e.code}")) from None
    value = d.get("ata") or d.get("eta")
    if not value:
        raise NotFound("Traqo لسا ما عنده تاريخ وصول")
    sailed = sorted(e["date"] for e in d.get("events_table") or [] if e.get("date") and re.search(r"depart|sail", str(e.get("status_description")), re.I))
    return {"dep": day(sailed[0][:10], "%Y-%m-%d") if sailed else None, "arr": day(value[:10], "%Y-%m-%d"),
            "status": f'{d.get("status")} – {d.get("origin") or "-"} → {d.get("destination") or "-"}',
            "note": f'مصدر طرف ثالث (Traqo) وبرقم الحاوية فقط | الوصول: {ACTUAL if d.get("ata") else EST}',
            "source": "traqocontainer.com", "ok": False}


def safecube(container, line):
    """SafeCube's official API, used when the other service has no answer."""
    if "safecube" in LIMIT:
        raise NotFound("SafeCube رفض المفتاح أو خلص رصيده")
    url = ("https://api.sinay.ai/container-tracking/api/v2/shipment?shipmentType=CT&route=false&ais=false"
           f"&shipmentNumber={container}&sealine={SAFECUBE[line]}")
    req = urllib.request.Request(url, headers={"API_KEY": os.environ["SAFECUBE_KEY"].strip(), "User-Agent": "shipment-tracker"})
    try:
        with urllib.request.urlopen(req, timeout=90) as f:
            d = json.load(f)
    except urllib.error.HTTPError as e:
        print("SafeCube", e.code, re.sub(r"[A-Z]{4}\d{7}", "*", e.read()[:300].decode("utf-8", "replace")), file=sys.stderr)
        if e.code in (401, 402, 403):
            LIMIT.add("safecube")
            raise NotFound("SafeCube رفض المفتاح أو خلص رصيده") from None
        raise NotFound("SafeCube ما لقى الحاوية" if e.code == 404 else f"SafeCube رجّع خطأ {e.code}") from None
    pod = (d.get("route") or {}).get("pod") or {}
    if not pod.get("date"):
        raise NotFound("SafeCube لسا ما عنده تاريخ وصول")
    box = next((c for c in d.get("containers") or [] if c.get("number") == container), {})
    events = sorted((e for e in box.get("events") or [] if e.get("date")), key=lambda e: e["date"])
    left = next((e for e in events if e.get("status") == "VDL"), None)  # vessel departure from first port
    came = next((e for e in events if e.get("status") == "VAD"), None)  # vessel arrival at the final port
    arr, actual = (came["date"], came.get("isActual")) if came else (pod["date"], pod.get("actual"))
    done = [e for e in events if e.get("isActual")]
    ship = ((came or left or {}).get("vessel") or {}).get("name")
    note = "مصدر طرف ثالث (SafeCube) وبرقم الحاوية فقط"
    if left:
        note += f" | المغادرة: {ACTUAL if left.get('isActual') else EST}"
    note += f" | الوصول: {ACTUAL if actual else EST}" + (f" | السفينة: {ship}" if ship else "")
    where = lambda x: ((x or {}).get("location") or {}).get("name") or "-"
    return {"dep": day(left["date"][:10], "%Y-%m-%d") if left else None, "arr": day(arr[:10], "%Y-%m-%d"),
            "status": f"{done[-1].get('description')} – {where(done[-1])}" if done
            else f"{(d.get('metadata') or {}).get('shippingStatus')} → {where(pod)}",
            "note": note, "source": "safecube.ai", "ok": False}


def lookup(fn, number, is_bl):
    error = None
    for _ in range(2):
        try:
            with sync_playwright() as p:
                browser = p.chromium.launch(channel="msedge", headless=True)
                try:
                    page = browser.new_page(viewport={"width": 1400, "height": 1200})
                    page.set_default_timeout(25000)
                    return fn(page, number, is_bl)
                finally:
                    browser.close()
        except NotFound as e:
            error = str(e)
        except Exception as e:
            error = f"خطأ تقني: {type(e).__name__}"
    return {"error": error}


def track(line, container, bl="", dest=""):
    """Returns dep, arr, status, note, source, ok."""
    line = ALIAS.get(line.replace("-", ""), line) or PREFIX.get(container[:4], "")
    bl = re.sub(r"[^A-Z0-9]", "", bl)
    if not re.fullmatch(r"[A-Z]{4}\d{7}", container):
        return {"dep": None, "arr": None, "status": "لم يتم الجلب", "note": "رقم الحاوية مو صحيح (4 أحرف و7 أرقام)", "source": "", "ok": False}
    services = [gocomet] if line == "WHL" else [traqo] if line in TRAQO and os.environ.get("TRAQO_KEY") else []
    if line in SAFECUBE and os.environ.get("SAFECUBE_KEY"):
        services.append(safecube)
    why = []
    for service in services:
        try:
            return service(container) if service is gocomet else service(container, line)
        except Exception as e:
            why.append(str(e) if isinstance(e, NotFound) else f"خطأ تقني: {type(e).__name__}")
    if why:
        return {"dep": None, "arr": None, "status": "لم يتم الجلب", "note": " | ".join(why),
                "source": MANUAL.get(line, "gocomet.com"), "ok": False}
    if line not in SITES:
        why = (f"موقع {line} بيرفض الدخول الآلي. لازم تفتح الرابط يدوياً" if line in MANUAL
               else "خط الملاحة غير معروف أو غير مدعوم. اكتب اسم الخط")
        return {"dep": None, "arr": None, "status": "لم يتم الجلب", "note": why, "source": MANUAL.get(line, ""), "ok": False}
    fn, host = SITES[line]
    a = lookup(fn, container, False)
    b = lookup(fn, bl, True) if bl else None
    res = {"dep": None, "arr": None, "status": "لم يتم التأكد", "source": host, "ok": False}
    for r in (a, b):
        if r and "error" in r:
            return {**res, "note": f"{r['error']} ({'البوليصة' if r is b else 'الحاوية'})"}
    if b:
        if container not in b["text"]:
            return {**res, "note": "رقم الحاوية مو موجود ضمن هذه البوليصة"}
        if a["arr"] != b["arr"] or (a["dep"] and b["dep"] and a["dep"] != b["dep"]):
            return {**res, "note": "نتيجة الحاوية ما طابقت نتيجة البوليصة، فما انكتب تاريخ"}
    best = {k: (b or {}).get(k) or a.get(k) for k in ("dep", "dep_kind", "arr", "arr_kind", "pod", "vessel")}
    status = a.get("status") or (b or {}).get("status")
    notes = ["مطابق بالحاوية والبوليصة" if b else "بالحاوية فقط، بدون مطابقة بوليصة"]
    if best["dep"]:
        notes.append(f"المغادرة: {best['dep_kind']}")
    if best["arr"]:
        notes.append(f"الوصول: {best['arr_kind']}")
    if a.get("warn"):
        notes.append("تنبيه: " + a["warn"])
    names, pod = PORTS.get(dest.strip()), best["pod"]
    if pod == "JOAQJ":
        pod = "AQABA (JOAQJ)"
    clash = bool(names and pod and not any(n in pod.upper() for n in names))
    if clash:
        notes.append(f"تنبيه: التاريخ لميناء {pod}، مو لـ{dest.strip()} المكتوبة بالملف")
    if names and not pod:
        notes.append("ميناء الوصول ما ظهر بالنتيجة")
    if best["vessel"]:
        notes.append(f"السفينة: {best['vessel']}")
    return {"dep": best["dep"], "arr": best["arr"], "status": status or "غير متوفرة", "note": " | ".join(notes),
            "source": host, "ok": bool(best["dep"] and best["arr"] and not clash and not a.get("warn"))}


def clean(v):
    return re.sub(r"\s+", "", str(v or "")).upper()


def previous(path):
    """Last completed output, by container, so a failed check never loses a known date."""
    if not path.exists():
        return {}
    ws = load_workbook(path).active
    return {clean(v[3]): v for v in ws.iter_rows(min_row=2, max_col=11, values_only=True) if v[3] and v[6]}


def run_file(path, known=None, only_missing=False):
    """known: earlier rows by container. only_missing: look up just the rows without a date."""
    from copy import copy
    out = path.with_name(path.stem + " - مكمل.xlsx")
    old = {**(known or {}), **previous(out)}
    wb = load_workbook(path)
    ws = wb["Tracking"] if "Tracking" in wb.sheetnames else wb.active
    rows = [r for r in range(2, ws.max_row + 1) if clean(ws.cell(r, 4).value)]
    print(f"{len(rows)} شحنات، انتظر شوي...")
    with ThreadPoolExecutor(3) as pool:
        keys = [(clean(ws.cell(r, 2).value), clean(ws.cell(r, 4).value), clean(ws.cell(r, 3).value),
                 str(ws.cell(r, 5).value or "")) for r in rows]
        once = list(dict.fromkeys(keys))  # several shipments can share a container: look it up once
        if only_missing:
            once = [k for k in once if k[1] not in old]
        found = dict(zip(once, pool.map(lambda k: track(*k), once)))
        results = [found.get(k) for k in keys]  # None: keep the earlier row as it is
    for col, title, width in ((9, "التحقق والملاحظات", 70), (10, "المصدر", 30), (11, "وقت الفحص", 22)):
        ws.cell(1, col, title)._style = copy(ws.cell(1, 8)._style)
        ws.column_dimensions[ws.cell(1, col).column_letter].width = width
    ws.column_dimensions["H"].width = 60
    now = datetime.now().replace(second=0, microsecond=0)
    for r, res in zip(rows, results):
        checked, typed = now, ws.cell(r, 7).value
        last = old.get(clean(ws.cell(r, 4).value))
        if res is None:
            checked = last[10] or now
            res = {"dep": last[5], "arr": last[6], "status": last[7], "note": last[8] or "", "source": last[9],
                   "ok": "مطابق" in str(last[8]) and "تنبيه" not in str(last[8])}
        elif not res["arr"] and typed:
            res = {**res, "arr": typed, "dep": ws.cell(r, 6).value, "status": ws.cell(r, 8).value or "مدخل يدوياً",
                   "note": "تاريخ مدخل يدوياً بالملف الأصلي | " + res["note"]}
        elif not res["arr"] and last:
            checked = last[10] or now
            res = {**res, "dep": last[5], "arr": last[6], "status": last[7], "source": last[9],
                   "note": f"آخر تاريخ معروف، ما تحدّث بهالفحص | {res['note']}"}
        color = "C6EFCE" if res["ok"] else "FFEB9C" if res["arr"] else "FFC7CE"
        for col, val in ((6, res["dep"]), (7, res["arr"]), (8, res["status"]), (9, res["note"]), (10, res["source"]), (11, checked)):
            c = ws.cell(r, col)
            if col > 8:
                c._style = copy(ws.cell(r, 8)._style)
            if val is None and c.value is not None:
                continue  # never wipe a date the user typed
            c.value = val
            if col in (6, 7):
                c.number_format = "dd/mm/yyyy"
            if col == 11:
                c.number_format = "dd/mm/yyyy hh:mm"
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.fill = PatternFill("solid", fgColor=color)
        longest = max(len(res["note"]) / 45, len(res["status"]) / 38)
        ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0, 22 * (int(longest) + 1))
        print(ws.cell(r, 1).value, "|", res["dep"], "|", res["arr"], "|", res["status"], "|", res["note"])
    try:
        wb.save(out)
    except PermissionError:
        out = path.with_name(f"{path.stem} - مكمل {now:%Y-%m-%d %H%M}.xlsx")
        wb.save(out)
    print("انحفظ:", out)
    return out


def main():
    args = sys.argv[1:]
    if "--daily" in args:  # scheduled run: no window, so write to a log
        args.remove("--daily")
        sys.stdout = sys.stderr = open(HERE / "daily.log", "w", encoding="utf-8", buffering=1)
        print("بدأ:", datetime.now())
    else:
        sys.stdout.reconfigure(encoding="utf-8")
    if args and re.fullmatch(r"[A-Za-z]{4}\d{7}", args[0]):
        r = track(args[1].upper() if len(args) > 1 else "", args[0].upper())
        print(f"المغادرة: {r['dep']}\nالوصول: {r['arr']}\nالحالة: {r['status']}\nملاحظات: {r['note']}\nالمصدر: {r['source']}")
    else:
        run_file(Path(args[0]) if args else HERE / "shipments tracking.xlsx")


if __name__ == "__main__":
    main()
