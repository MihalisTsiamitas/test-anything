"""Δοκιμές: βήμα που κλείνει την εφαρμογή (closes_app: true). Το κλείσιμο στο τελευταίο βήμα δίνει
OK (όχι ΚΡΙΣΙΜΟ), η επόμενη εγγραφή ξανανοίγει την εφαρμογή με το start:, ερώτηση στο κλείσιμο
απαντιέται από το answers, εφαρμογή που δεν κλείνει = ΣΦΑΛΜΑ, και ο έλεγχος (check) δέχεται το
closes_app μόνο στο τελευταίο βήμα του steps."""
import csv
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fakes  # noqa: E402
from fakes import El, Win, W  # noqa: E402

fakes.install()
os.chdir(tempfile.mkdtemp())
sys.path.insert(0, sys.argv[1] if len(sys.argv) > 1 else fakes.SCRIPTS)
import testanything as R  # noqa: E402

R.PAUSE, R.WAIT_AFTER_CLICK, R.WAIT_AFTER_FIELD, R.FIND_TIMEOUT = 0, 0.3, 0.1, 1
R.HUMAN_PACE, R.NOTIFY, R.SCREENSHOT_ON_MESSAGE, R.EMERGENCY_STOP = 0, False, False, False
results = []


def ok(cond, msg):
    results.append((bool(cond), msg))
    print(("PASS " if cond else "FAIL ") + msg)


def rows_of(run_dir):
    with open(os.path.join(run_dir, "results.csv"), encoding="utf-8-sig") as f:
        return list(csv.DictReader(f, delimiter=";"))


def write(name, text):
    with open(name, "w", encoding="utf-8") as f:
        f.write(text)


# ------------------------------------------------ δοκιμαστική εφαρμογή «Demo Notes» που κλείνει
app = {"alive": True, "starts": 0, "closes": True, "ask_on_close": False}
saved = []


def _connect(self, **kw):
    if not app["alive"]:
        raise RuntimeError("δεν βρέθηκε παράθυρο")
    return self


def _start(self, cmd):
    app["starts"] += 1
    make_app()
    return self


fakes.Application.connect = _connect
fakes.Application.start = _start
fakes.Application.is_process_running = lambda self: app["alive"]


def quit_app():
    app["alive"] = False
    W.main.open = False
    W.popups.clear()


def ask_save():
    box = Win("Demo Notes", [], rect=(300, 300, 600, 400))

    def no(e, b, d):
        W.close(box)
        quit_app()
    box.children = [El("Text", "Να αποθηκευτούν οι αλλαγές;", (310, 310, 590, 330)),
                    El("Button", "Ναι", (360, 360, 420, 385), on_click=lambda e, b, d: W.close(box)),
                    El("Button", "Όχι", (430, 360, 490, 385), on_click=no)]
    W.show(box)


def make_app():
    W.__init__()
    app["alive"] = True
    text = El("Edit", "", (200, 120, 400, 140))

    def close(e, b, d):
        if app["ask_on_close"]:
            ask_save()
        elif app["closes"]:
            quit_app()
    W.main = Win("Demo Notes", [
        El("Text", "Κείμενο", (110, 120, 190, 140)), text,
        El("Button", "Save", (10, 10, 60, 30), on_click=lambda e, b, d: saved.append(text.value)),
        El("Button", "Close", (740, 0, 800, 20), on_click=close)], cls="Notepad")


STEPS = """app: "Demo Notes"
start: "notes.exe"
parameters:
  Text: {ask: "Text?"}
steps:
  - fill: {"Κείμενο": "${Text}"}
  - click: "Save"
    saves: true
  - click: "Close"
    closes_app: true
"""
write("notes.csv", "Text\nπρώτο\nδεύτερο\nτρίτο\n")


def reset(**kw):
    app.update({"alive": True, "starts": 0, "closes": True, "ask_on_close": False}, **kw)
    saved.clear()
    make_app()


# ================================================ 1. κλείσιμο στο τέλος κάθε εγγραφής: OK + ξανανοίγει
reset()
write("notes.yaml", STEPS)
r = rows_of(R.run("notes.yaml", "notes.csv"))
st = [x["Αποτέλεσμα"] for x in r]
ok(st == ["OK", "OK", "OK"], f"closes_app: κάθε εγγραφή OK, όχι ΚΡΙΣΙΜΟ: {st} {[x['Μήνυμα'] for x in r]}")
ok(saved == ["πρώτο", "δεύτερο", "τρίτο"], f"όλες οι εγγραφές έγιναν: {saved}")
ok(app["starts"] == 2, f"η εφαρμογή ξανάνοιξε με το start: για τις εγγραφές 2 και 3: {app['starts']}")

# ================================================ 2. χωρίς closes_app: το κλείσιμο μένει ΚΡΙΣΙΜΟ
reset()
write("plain.yaml", STEPS.replace("    closes_app: true\n", ""))
r = rows_of(R.run("plain.yaml", "notes.csv"))
ok(r[0]["Αποτέλεσμα"] == "ΚΡΙΣΙΜΟ" and "έκλεισε" in r[0]["Μήνυμα"],
   f"χωρίς closes_app, εφαρμογή που κλείνει = ΚΡΙΣΙΜΟ (όπως πριν): {r[0]['Αποτέλεσμα']} {r[0]['Μήνυμα']}")
ok(saved == ["πρώτο"], f"μετά το ΚΡΙΣΙΜΟ δεν τρέχει άλλη εγγραφή: {saved}")

# ================================================ 3. ερώτηση στο κλείσιμο, απάντηση από το answers
reset(ask_on_close=True)
write("ask.yaml", STEPS.replace('start: "notes.exe"\n',
                                'start: "notes.exe"\nanswers:\n  "Να αποθηκευτούν": "Όχι"\n'))
r = rows_of(R.run("ask.yaml", "notes.csv"))
st = [x["Αποτέλεσμα"] for x in r]
ok(st == ["OK", "OK", "OK"] and app["starts"] == 2,
   f"ερώτηση στο κλείσιμο απαντήθηκε και η εφαρμογή έκλεισε: {st}, starts={app['starts']}")

# ================================================ 4. η εφαρμογή δεν κλείνει: ΣΦΑΛΜΑ, όχι κόλλημα
reset(closes=False)
R.HANG_TIMEOUT = 1
write("one.csv", "Text\nμόνο\n")
r = rows_of(R.run("notes.yaml", "one.csv"))
R.HANG_TIMEOUT = 60
ok(r[0]["Αποτέλεσμα"] == "ΣΦΑΛΜΑ" and "δεν έκλεισε" in r[0]["Μήνυμα"] and r[0]["Αποθήκευση"] == "ναι",
   f"εφαρμογή που δεν κλείνει = ΣΦΑΛΜΑ μετά την αποθήκευση: {r[0]['Αποτέλεσμα']} {r[0]['Μήνυμα'][:90]}")

# ================================================ 5. χωρίς start: η 2η εγγραφή σταματά ως ΚΡΙΣΙΜΟ
reset()
write("nostart.yaml", STEPS.replace('start: "notes.exe"\n', ""))
r = rows_of(R.run("nostart.yaml", "notes.csv"))
ok(r[0]["Αποτέλεσμα"] == "OK" and r[1]["Αποτέλεσμα"] == "ΚΡΙΣΙΜΟ" and "start:" in r[1]["Μήνυμα"],
   f"χωρίς start: 1η OK, 2η ΚΡΙΣΙΜΟ με εξήγηση: {[(x['Αποτέλεσμα'], x['Μήνυμα'][:60]) for x in r[:2]]}")
ok(saved == ["πρώτο"], f"χωρίς start: δεν τρέχει τίποτα μετά: {saved}")
warn = R._warnings({"steps": [{"click": "Close", "closes_app": True}]})
ok(any("start:" in w for w in warn), "το check προειδοποιεί για closes_app χωρίς start:")
ok(not any("start:" in w for w in R._warnings({"start": "x.exe", "steps": [{"click": "Close", "closes_app": True}]})),
   "με start: καμία προειδοποίηση για closes_app")

# ================================================ 6. έλεγχος μορφής (check)
good = R._check_steps([{"click": "Save"}, {"click": "Close", "closes_app": True}], {})
ok(good == [], f"closes_app στο τελευταίο βήμα: δεκτό {good}")
for desc, steps, where, expect in [
        ("όχι στο τελευταίο βήμα", [{"click": "Close", "closes_app": True}, {"click": "Save"}], "steps", "τελευταίο"),
        ("σε fill", [{"fill": {"Κείμενο": "x"}, "closes_app": True}], "steps", "όχι σε «fill»"),
        ("όχι true", [{"click": "Close", "closes_app": "yes"}], "steps", "θέλει  true"),
        ("μαζί με optional", [{"click": "Close", "closes_app": True, "optional": True}], "steps", "δεν συνδυάζεται"),
        ("στο on_error", [{"click": "Close", "closes_app": True}], "on_error", "τελευταίο")]:
    errs = R._check_steps(steps, {}, where)
    ok(len(errs) == 1 and expect in errs[0], f"closes_app {desc}: απορρίπτεται ({errs})")
inner = R._check_steps([{"for_each_line": [{"click": "Close", "closes_app": True}]}], {})
ok(len(inner) == 1 and "τελευταίο" in inner[0], f"closes_app μέσα σε for_each_line: απορρίπτεται ({inner})")

failed = [m for c, m in results if not c]
print(f"\n{len(results) - len(failed)} πέρασαν, {len(failed)} απέτυχαν")
sys.exit(1 if failed else 0)
