"""Δοκιμή: έλεγχος αποτελέσματος κάθε βήματος (then:).

Μετά το βήμα ο αυτοματισμός ελέγχει, χωρίς εικόνες και χωρίς AI, ότι έγινε αυτό που έπρεπε:
άνοιξε / έκλεισε παράθυρο, φαίνεται κείμενο, χάθηκε στοιχείο, ενεργοποιήθηκε κουμπί, πεδίο έχει
τιμή. Περιμένει έως να ισχύσει (ή το όριο χρόνου) και δεν ξαναπατά ποτέ το βήμα. Το πρόχειρο της
καταγραφής βάζει μόνο του then: όταν μετά από ένα βήμα άνοιξε ή έκλεισε φόρμα. Σε σφάλμα γράφεται
και κείμενο με τα στοιχεία της οθόνης (error_…_elements.txt).
"""
import glob
import os
import sys
import tempfile
import threading

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fakes  # noqa: E402
from fakes import El, Win, W  # noqa: E402

sys.path.insert(0, sys.argv[1] if len(sys.argv) > 1 else fakes.SCRIPTS)
fakes.install()
os.chdir(tempfile.mkdtemp())
import yaml  # noqa: E402
import desktop_events as de  # noqa: E402
import testanything as R  # noqa: E402

R.PAUSE, R.WAIT_AFTER_CLICK, R.WAIT_AFTER_FIELD, R.FIND_TIMEOUT = 0, 0.2, 0.05, 1
R.HUMAN_PACE, R.NOTIFY, R.SCREENSHOT_ON_MESSAGE = 0, False, False
results = []


def ok(cond, msg):
    results.append((bool(cond), msg))
    print(("PASS " if cond else "FAIL ") + msg)


def raises(fn, exc, word=""):
    try:
        fn()
    except exc as e:
        return word in str(e)
    return False


def error_of(fn):
    try:
        fn()
    except Exception as e:
        return str(e)
    return ""


def later(delay, fn):
    threading.Timer(delay, fn).start()


# ================================================ 1. μορφή του then (check)
ok(R._then_conditions("Αποθηκεύτηκε") == [("shows", "Αποθηκεύτηκε")], "σκέτο κείμενο = shows")
ok(R._then_conditions({"window": "Παραγγελία", "gone": ["Φόρτωση", "Αναμονή"],
                       "value": {"Σύνολο": "35,00"}, "timeout": 5})
   == [("window", "Παραγγελία"), ("gone", "Φόρτωση"), ("gone", "Αναμονή"),
       ("value", ("Σύνολο", "35,00"))], "πολλοί έλεγχοι μαζί, λίστα τιμών, timeout εκτός ελέγχων")
ok(R._then_timeout({"window": "X", "timeout": 5}) == 5.0 and R._then_timeout("X") is None,
   "then: timeout σε δευτ.")
errs = R._check_steps([
    {"click": "Νέα", "then": {"window": "Παραγγελία"}},
    {"click": "Νέα", "then": {"opened": "Παραγγελία"}},
    {"click": "Νέα", "then": ""},
    {"click": "Νέα", "then": {"value": "35"}},
    {"click": "Νέα", "then": "Λάθος", "expect_error": "Λάθος"},
    {"click": "Νέα", "then": {"shows": "${Μήνυμα}", "value": {"Σύνολο": "${Σύνολο}"}}},
], {})
ok(len(errs) == 4 and all(f"βήμα {n}" in e for n, e in zip((2, 3, 4, 5), errs)),
   f"check: άγνωστο κλειδί / κενό / value χωρίς ετικέτα / με expect_error -> σφάλμα: {errs}")
errs = R._check_steps([{"click": "Νέα", "then": {"timeout": 3}}], {})
ok(errs and "κανέναν έλεγχο" in errs[0], "then μόνο με timeout -> σφάλμα")
ok(R._then_for_row({"shows": "${M}", "window": "X"}, {"M": ""}) == {"window": "X"}
   and R._then_for_row("${M}", {"M": "  "}) is None
   and R._then_for_row({"shows": "${M}", "timeout": 3}, {"M": ""}) is None,
   "κενή στήλη CSV: ο έλεγχος αυτός παραλείπεται")
ok(R._then_for_row({"value": {"Σύνολο": "${S}", "Έκπτωση": ""}}, {"S": ""})
   == {"value": {"Έκπτωση": ""}},
   "value: κενό από CSV = χωρίς έλεγχο, σκέτο \"\" στο YAML = πρέπει να είναι κενό")
ok(R._then_for_row({"value": {"${F}": "5"}}, {"F": "Ποσότητα"}) == {"value": {"Ποσότητα": "5"}},
   "value: και η ετικέτα παίρνει τιμή από το CSV")
bad_t = [R._check_steps([{"click": "Νέα", "then": {"window": "X", "timeout": t}}], {})
         for t in ("nan", "inf", -1, "abc", True, 99999)]
ok(all(e and "timeout" in e[0] for e in bad_t), f"then: timeout άκυρο -> σφάλμα: {bad_t}")
ok(R._check_steps([{"click": "Νέα", "then": {"window": "X", "timeout": "${T}"}}], {}) == []
   and R._then_timeout({"window": "X", "timeout": "2,5"}) == 2.5,
   "then: timeout από στήλη: ελέγχεται στην εκτέλεση· δεκτό και «2,5»")
ok(R._check_steps([{"click": "Νέα", "then": "Αποθηκεύτηκε", "expect_error": "${Σφάλμα}"}], {}) == [],
   "then + expect_error από στήλη: επιτρέπεται (ελέγχεται όπου η στήλη είναι κενή)")
errs = R._check_steps([{"for_each_line": [{"click": "Νέα"}], "then": "Αποθηκεύτηκε"}], {})
ok(errs and "for_each_line" in errs[0], f"then στο for_each_line -> σφάλμα: {errs}")
objs = {"loader": "type:Text and name:Φόρτωση", "total": "Σύνολο"}
ok(R._check_steps([{"click": "Νέα", "then": {"gone": "@loader", "value": {"@total": "1"}}}], objs) == [],
   "then με @όνομα της αποθήκης στοιχείων: δεκτό")
errs = R._check_steps([{"click": "Νέα", "then": {"gone": "@λείπει"}}], objs)
ok(errs and "@λείπει" in errs[0], f"then με άγνωστο @όνομα -> σφάλμα: {errs}")


# ================================================ 2. αυτοματισμός: then σε πραγματικά βήματα
def make_app():
    W.__init__()
    global form, total, save, loading, status
    form = Win("Παραγγελία", [El("Edit", "Κωδικός", (20, 40, 200, 60)),
                              El("Button", "OK", (20, 80, 80, 100),
                                 on_click=lambda e, b, d: later(0.4, lambda: W.close(form)))])
    total = El("Edit", "Σύνολο", (300, 40, 400, 60), readonly=True)
    save = El("Button", "Αποθήκευση", (300, 80, 400, 100), enabled=False)
    loading = El("Text", "Φόρτωση…", (300, 120, 400, 140))
    status = El("Text", "", (10, 560, 400, 580))

    def calc(e, b, d):
        def go():
            total.value = "35,00"
            save.enabled = True
            loading.visible = False
            status.name = "Υπολογίστηκε το σύνολο"
        later(0.5, go)
    W.main = Win("ERP", [El("Button", "Νέα", (20, 20, 80, 40),
                            on_click=lambda e, b, d: W.show(form, delay=0.5)),
                         El("Button", "Υπολογισμός", (100, 20, 180, 40), on_click=calc),
                         El("Button", "Τίποτα", (200, 20, 260, 40)),
                         total, save, loading, status], cls="ERPMain")


make_app()
bot = R.Robot("ERP")
bot.reset_baseline()
bot.do({"click": "Νέα", "then": {"window": "Παραγγελία"}}, {})
ok(bot.step_log[-1][4] == "OK · επιβεβαιώθηκε: άνοιξε «Παραγγελία»",
   f"then window: η φόρμα άνοιξε με καθυστέρηση, περίμενε, OK: {bot.step_log[-1][4]}")
ok(form in W.popups, "η φόρμα έμεινε ανοιχτή (δεν κλείστηκε σαν μήνυμα)")
bot.do({"click": "OK", "then": {"closed": "Παραγγελία"}}, {})
ok(form not in W.popups and "έκλεισε «Παραγγελία»" in bot.step_log[-1][4],
   "then closed: περίμενε να κλείσει η φόρμα")
bot.do({"click": "Υπολογισμός",
        "then": {"value": {"Σύνολο": "35,00"}, "enabled": "Αποθήκευση", "gone": "Φόρτωση",
                 "shows": "Υπολογίστηκε"}}, {})
out = bot.step_log[-1][4]
ok(all(w in out for w in ("«Σύνολο» = «35,00»", "ενεργό «Αποθήκευση»", "χάθηκε «Φόρτωση»",
                          "φαίνεται «Υπολογίστηκε»")),
   f"then value + enabled + gone + shows μαζί, όλα επιβεβαιώθηκαν: {out}")

make_app()
bot = R.Robot("ERP")
bot.reset_baseline()
clicks = len(W.clicks)
ok(raises(lambda: bot.do({"click": "Τίποτα", "then": {"window": "Τιμολόγιο", "timeout": 1}}, {}),
          R.AppError, "δεν άνοιξε το παράθυρο «Τιμολόγιο» (περίμενα 1 δευτ.)"),
   "then που δεν ισχύει -> ΣΦΑΛΜΑ με αυτό που λείπει και τον χρόνο")
ok(len(W.clicks) == clicks + 1, "το βήμα ΔΕΝ ξαναπατήθηκε (όχι διπλή καταχώρηση)")
ok(bot.step_log[-1][4].startswith("ΣΦΑΛΜΑ"), "στην αναφορά το βήμα φαίνεται ΣΦΑΛΜΑ")
ok(raises(lambda: bot.do({"click": "Τίποτα", "then": {"value": {"Σύνολο": "35,00"},
                                                      "timeout": 0.5}}, {}),
          R.AppError, "«Σύνολο» δείχνει «» αντί για «35,00»"), "then value: δείχνει τι βρήκε")
ok(raises(lambda: bot.do({"click": "Τίποτα", "then": {"enabled": "Αποθήκευση", "timeout": 0.5}},
                         {}), R.AppError, "ανενεργό (γκρίζο)"), "then enabled: κουμπί γκρίζο")
ok(raises(lambda: bot.do({"click": "Τίποτα", "then": {"gone": "Φόρτωση", "timeout": 0.5}}, {}),
          R.AppError, "φαίνεται ακόμα το «Φόρτωση"), "then gone: φαίνεται ακόμα")

bot.do({"click": "Τίποτα", "then": "${Μήνυμα}"}, {"Μήνυμα": ""})
ok(bot.step_log[-1][4] == "OK", "κενή στήλη CSV στο then: χωρίς έλεγχο σε αυτή την εγγραφή")
bot.do({"click": "Τίποτα", "then": {"value": {"Σύνολο": "${Σ}"}}}, {"Σ": ""})
ok(bot.step_log[-1][4] == "OK", "κενή στήλη CSV στο then: value: χωρίς έλεγχο")
ok(raises(lambda: bot.do({"click": "Τίποτα", "then": {"window": "X", "timeout": "${T}"}},
                         {"T": "abc"}), R.AppError, "timeout"),
   "then: timeout άκυρο από το CSV -> ΣΦΑΛΜΑ στην εκτέλεση")

# μήνυμα από ΠΡΟΗΓΟΥΜΕΝΟ βήμα δεν μετρά για το shows αυτού του βήματος
bot.recent.append(("Πληροφορία", "Πληροφορία", "Αποθηκεύτηκε"))
ok(raises(lambda: bot.do({"click": "Τίποτα", "then": {"shows": "Αποθηκεύτηκε", "timeout": 0.5}},
                         {}), R.AppError, "δεν φαίνεται"),
   "then shows: παλιό μήνυμα (πριν από το βήμα) δεν μετρά")

# τίτλος του κύριου παραθύρου: μετρά μόνο αν ΑΛΛΑΞΕ στο βήμα (Explorer -> «Downloads»)
ok(raises(lambda: bot.do({"click": "Τίποτα", "then": {"window": "ERP", "timeout": 0.5}}, {}),
          R.AppError, "δεν άνοιξε"), "then window: ο τίτλος που είχε ήδη το κύριο ΔΕΝ μετρά")
W.main.children[2].on_click = lambda e, b, d: setattr(W.main, "name", "ERP - Downloads")
bot.do({"click": "Τίποτα", "then": {"window": "Downloads", "timeout": 1}}, {})
ok("άνοιξε «Downloads»" in bot.step_log[-1][4], "then window: ο τίτλος του κύριου άλλαξε -> OK")
W.main.name = "ERP"
W.main.children[2].on_click = None

# @όνομα της αποθήκης στοιχείων μέσα στο then
bot.objects = {"loader": "Φόρτωση", "total": "Σύνολο", "save": "Αποθήκευση"}
bot.do({"click": "Υπολογισμός",
        "then": {"gone": "@loader", "enabled": "@save", "value": {"@total": "35,00"}}}, {})
ok("χάθηκε «Φόρτωση»" in bot.step_log[-1][4] and "«Σύνολο» = «35,00»" in bot.step_log[-1][4],
   f"then με @όνομα: λύθηκε όπως στις ενέργειες: {bot.step_log[-1][4]}")

# «χάθηκε» μετρά μόνο αν λείπει σε 2 συνεχόμενους ελέγχους (και με timeout 0)
calls, real = [], bot._then_fails
bot._then_fails = lambda k, v, b=None: calls.append(k) or real(k, v, b)
bot.do({"click": "Τίποτα", "then": {"gone": "Φόρτωση", "timeout": 0}}, {})
del bot._then_fails
ok(calls == ["gone", "gone"] and "χάθηκε" in bot.step_log[-1][4],
   f"then gone: επιβεβαίωση σε 2 ελέγχους, ακόμα και με timeout 0: {calls}")
hung = R._is_hung
R._is_hung = lambda h: True
bot.wait_responsive = lambda what: None      # μόνο ο έλεγχος του then βλέπει «δεν αποκρίνεται»
try:
    msg = error_of(lambda: bot.check_then({"gone": "Φόρτωση", "timeout": 0.5}, {}, "x",
                                          bot._then_before()))
finally:
    R._is_hung = hung
    del bot.wait_responsive
ok("δεν αποκρίνεται" in msg, f"then gone: εφαρμογή που δεν αποκρίνεται ΔΕΝ μετρά ως «χάθηκε»: {msg}")
bot.do({"click": "Υπολογισμός", "then": "${Μήνυμα}"}, {"Μήνυμα": "Υπολογίστηκε"})
ok("φαίνεται «Υπολογίστηκε»" in bot.step_log[-1][4], "then από στήλη του CSV")

# μήνυμα σφάλματος της εφαρμογής ενώ περιμένει το then: ΣΦΑΛΜΑ αμέσως (όχι αναμονή 30 δευτ.)
make_app()
bot = R.Robot("ERP")
bot.reset_baseline()
err_box = Win("Σφάλμα", [El("Text", "Λάθος κωδικός", (10, 10, 200, 30)),
                         El("Button", "OK", (10, 40, 60, 60),
                            on_click=lambda e, b, d: W.close(err_box))])
W.main.children[2].on_click = lambda e, b, d: W.show(err_box, delay=0.4)
t0 = R.time.time()
msg = error_of(lambda: bot.do({"click": "Τίποτα", "then": {"window": "Τιμολόγιο"}}, {}))
ok("Λάθος κωδικός" in msg and R.time.time() - t0 < 10,
   f"μήνυμα σφάλματος κατά την αναμονή του then -> ΣΦΑΛΜΑ αμέσως: {msg}")

# κλειδωμένο κύριο παράθυρο: το «δεν βρέθηκε» λέει από ποιο παράθυρο
make_app()
bot = R.Robot("ERP")
bot.reset_baseline()
W.show(form)
R.win32gui.IsWindowEnabled = lambda h: False
try:
    msg = error_of(lambda: bot.find("Κουμπί που λείπει", timeout=0))
finally:
    del R.win32gui.IsWindowEnabled
ok("κλειδωμένο από άλλο παράθυρο «Παραγγελία»" in msg,
   f"δεν βρέθηκε + κύριο παράθυρο κλειδωμένο -> λέει ποιο παράθυρο το κλειδώνει: {msg}")
msg = error_of(lambda: bot.find("Κουμπί που λείπει", timeout=0))
ok(msg == "Δεν βρέθηκε στοιχείο «Κουμπί που λείπει»", f"χωρίς κλείδωμα: κανονικό μήνυμα: {msg}")


# ================================================ 3. πρόχειρο από την καταγραφή
APP = "erp#9"


def ev(t, typ, **kw):
    base = {"t": t, "type": typ, "app": APP, "window_kind": "main", "window_title": "ERP"}
    base.update(kw)
    return base


rec = [ev(1.0, "click", name="Νέα", control_type="Button", button="left", rel=[30, 30]),
       ev(1.5, "window_opened", kind="form", title="Παραγγελία", hwnd=7, window_kind="form"),
       ev(2.0, "click", name="OK", control_type="Button", button="left", rel=[40, 90],
          hwnd=7, window_kind="form"),
       ev(2.4, "window_closed", title="Παραγγελία", hwnd=7, window_kind="form"),
       ev(3.0, "window_closed", title="Πληροφορία", hwnd=8, window_kind="message")]
dr = de.to_draft_events(rec)
ok([d["type"] for d in dr] == ["click", "window", "click", "window_closed"],
   f"πρόχειρο: κλείσιμο φόρμας κρατιέται, κλείσιμο μηνύματος όχι: {[d['type'] for d in dr]}")
draft = R.draft_yaml("ERP", dr)
ok('    then: {window: "Παραγγελία"}' in draft and "wait_for" not in draft,
   "πρόχειρο: then window στο κλικ που άνοιξε τη φόρμα (αντί για wait_for)")
ok('    then: {closed: "Παραγγελία"}' in draft, "πρόχειρο: then closed στο κλικ που την έκλεισε")
cfg = yaml.safe_load(draft)
ok(cfg["steps"][0] == {"click": "Νέα", "then": {"window": "Παραγγελία"}}
   and cfg["steps"][1] == {"click": "OK", "then": {"closed": "Παραγγελία"}},
   f"πρόχειρο: έγκυρο YAML με then στα σωστά βήματα: {cfg['steps']}")
ok(R._check_steps(cfg["steps"], {}) == [], "πρόχειρο: περνά τον έλεγχο μορφής")

first = de.to_draft_events([rec[1], ev(2.0, "click", name="Καταχώρηση", control_type="Button",
                                       button="left", rel=[30, 50], hwnd=7,
                                       window_kind="form")])
draft = R.draft_yaml("ERP", first)
ok("then:" not in draft and "wait_for" in draft,
   "φόρμα ανοιχτή πριν από το 1ο βήμα: wait_for όπως πριν (κανένα βήμα για then)")


# ================================================ 4. σφάλμα: στοιχεία της οθόνης σε κείμενο
def write(name, text):
    with open(name, "w", encoding="utf-8") as f:
        f.write(text)


make_app()
write("t.yaml", 'app: "ERP"\nsettings: {start_check: false}\nsteps:\n'
      '  - click: "Τίποτα"\n    then: {window: "Τιμολόγιο", timeout: 0.5}\n')
write("t.csv", "Run\n1\n")
run_dir = R.run("t.yaml", "t.csv")
with open(os.path.join(run_dir, "results.csv"), encoding="utf-8-sig") as f:
    res = f.read()
ok(";ΣΦΑΛΜΑ;" in res and "δεν άνοιξε το παράθυρο" in res, "run: then που δεν ισχύει -> ΣΦΑΛΜΑ")
dumps = glob.glob(os.path.join(run_dir, "error_001_*_elements.txt"))
text = open(dumps[0], encoding="utf-8").read() if dumps else ""
ok(dumps and "Παράθυρο: ERP" in text and "Υπολογισμός" in text,
   "σφάλμα: γράφτηκαν τα στοιχεία της οθόνης σε κείμενο (χωρίς εικόνα)")

failed = [m for c_, m in results if not c_]
print(f"\n{len(results) - len(failed)} πέρασαν, {len(failed)} απέτυχαν")
sys.exit(1 if failed else 0)
