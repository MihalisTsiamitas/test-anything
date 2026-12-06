"""Δοκιμές: ασφάλεια και τεκμηρίωση εκτέλεσης. Έκτακτη διακοπή (γωνία οθόνης, Ctrl+Shift+F12),
--resume χωρίς διπλές καταχωρήσεις, ασφαλής επανάληψη, βήμα-βήμα, φάκελος εκτέλεσης με SHA-256,
αναφορά HTML με εικόνες, ειδοποίηση, ανθρώπινη παύση, έξυπνη αναμονή χωρίς απώλεια μηνυμάτων,
αρχική οθόνη, on_error_answers, αρνητικές δοκιμές (expect_error)."""
import csv
import hashlib
import json
import os
import sys
import tempfile
import threading
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fakes  # noqa: E402
from fakes import El, Win, W  # noqa: E402

fakes.install()
os.chdir(tempfile.mkdtemp())
sys.path.insert(0, sys.argv[1] if len(sys.argv) > 1 else fakes.SCRIPTS)
import testanything as R  # noqa: E402

R.PAUSE, R.WAIT_AFTER_CLICK, R.WAIT_AFTER_FIELD, R.FIND_TIMEOUT = 0, 0.3, 0.1, 1
R.HUMAN_PACE, R.NOTIFY, R.SCREENSHOT_ON_MESSAGE = 0, False, False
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


# ------------------------------------------------ δοκιμαστική εφαρμογή «Demo ERP»
state = {"fixed": False, "flaky": 0, "next": 5001}
received = []


def message(title, text, delay=0.0):
    box = Win(title, [], rect=(300, 300, 600, 400))
    box.children = [El("Text", text, (310, 310, 590, 330)),
                    El("Button", "OK", (420, 360, 480, 385), on_click=lambda e, b, d: W.close(box))]
    W.show(box, delay=delay)


def order_form():
    f = Win("Νέα παραγγελία", [], rect=(100, 100, 700, 400))
    cust = El("Edit", "", (200, 120, 400, 140))
    qty = El("Edit", "", (200, 160, 400, 180))

    def cust_tab(el):
        v = el.value.strip()
        if v == "BAD" and not state["fixed"]:
            message("Σφάλμα", "Σφάλμα: ο πελάτης BAD δεν υπάρχει")
        elif v == "FLAKY" and state["flaky"] == 0:
            state["flaky"] = 1
            message("Σφάλμα", "Σφάλμα σύνδεσης, δοκιμάστε ξανά")
        W.focus = qty
    cust.on_tab = cust_tab

    def save(e, b, d):
        if cust.value.strip() == "ERRSAVE":
            return message("Σφάλμα", "Σφάλμα κατά την αποθήκευση")
        n = state["next"]
        state["next"] += 1
        received.append((n, cust.value, qty.value))
        last.name = str(n)
        W.close(f)
        message("Πληροφορία", f"Η παραγγελία {n} καταχωρήθηκε.")
    f.children = [El("Text", "Πελάτης", (110, 120, 190, 140)), cust,
                  El("Text", "Ποσότητα", (110, 160, 190, 180)), qty,
                  El("Button", "Αποθήκευση", (200, 350, 300, 380), on_click=save),
                  El("Button", "Ακύρωση", (320, 350, 420, 380), on_click=lambda e, b, d: W.close(f))]
    return f


last = El("Text", "-", (300, 60, 360, 80))
comment = El("Edit", "", (150, 200, 400, 220))


def make_app():
    W.__init__()
    W.main = Win("Demo ERP", [
        El("Button", "Νέα", (10, 10, 60, 30), on_click=lambda e, b, d: W.show(order_form())),
        El("Button", "Ping", (70, 10, 120, 30)),
        El("Button", "Αργό", (130, 10, 180, 30),
           on_click=lambda e, b, d: message("Σφάλμα", "Σφάλμα: ο διακομιστής απέρριψε", delay=1.0)),
        El("Text", "Τελευταία", (200, 60, 290, 80)), last,
        El("Text", "Σχόλιο", (60, 200, 140, 220)), comment,
        El("StatusBar", "Έτοιμο", (0, 560, 800, 580))], cls="FNWND3190")


STEPS = """app: "Demo ERP"
parameters:
  Πελάτης: {ask: "Πελάτης;"}
  Ποσότητα: {ask: "Ποσότητα;", type: number}
steps:
  - click: "Νέα"
  - wait_for: "Νέα παραγγελία"
  - fill: {"Πελάτης": "${Πελάτης}", "Ποσότητα": "${Ποσότητα}"}
  - click: "Αποθήκευση"
    saves: true
  - capture: {"Αριθμός": "Τελευταία"}
on_error:
  - click: "Ακύρωση"
"""
write("orders.yaml", STEPS)
write("orders.csv", "Πελάτης;Ποσότητα\nCUST1;1\nBAD;2\nERRSAVE;3\nFLAKY;4\n")


class _Img:
    def save(self, path):
        with open(path, "wb") as f:
            f.write(b"\x89PNG\r\n\x1a\nfake")


# ================================================ 1. επανάληψη, φάκελος, αναφορά, ειδοποίηση
make_app()
Win.capture_as_image = lambda self: _Img()          # εικόνες-τεκμήρια χωρίς πραγματική οθόνη
R.SCREENSHOT_ON_MESSAGE, R.NOTIFY = True, True
notified = []
R._notify = lambda title, text: notified.append((title, text))
run1 = R.run("orders.yaml", "orders.csv")
R.SCREENSHOT_ON_MESSAGE, R.NOTIFY = False, False
r1 = rows_of(run1)
st = [(r["Αποτέλεσμα"], r["Αποθήκευση"], r["Προσπάθειες"]) for r in r1]
ok(st == [("OK", "ναι", "1"), ("ΣΦΑΛΜΑ", "όχι", "2"), ("ΣΦΑΛΜΑ", "ναι", "1"), ("OK", "ναι", "2")],
   f"επανάληψη μόνο πριν από την αποθήκευση: {st}")
ok("1η προσπάθεια" in r1[3]["Μήνυμα"] and "σύνδεσης" in r1[3]["Μήνυμα"],
   f"η αποτυχημένη 1η προσπάθεια φαίνεται στο μήνυμα: {r1[3]['Μήνυμα'][:120]}")
ok([x[1] for x in received] == ["CUST1", "FLAKY"], f"η εφαρμογή παρέλαβε: {received}")
ok([r["Αριθμός"] for r in r1] == ["5001", "", "", "5002"], "capture στον φάκελο της εκτέλεσης")
ok(os.path.dirname(run1) == "runs" and os.path.basename(run1).endswith("_orders"),
   f"φάκελος εκτέλεσης runs/<ημερομηνία>_orders: {run1}")
need = ["results.csv", "report.html", "robot_run.log", "run_info.json", "SHA256SUMS.txt",
        "inputs/orders.yaml", "inputs/orders.csv"]
ok(all(os.path.exists(os.path.join(run1, n)) for n in need), f"αρχεία εκτέλεσης: {sorted(os.listdir(run1))}")
sums = [ln.split("  ", 1) for ln in open(os.path.join(run1, "SHA256SUMS.txt"), encoding="utf-8").read().splitlines()]
bad = [n for h, n in sums if hashlib.sha256(open(os.path.join(run1, n), "rb").read()).hexdigest() != h]
ok(len(sums) >= 7 and not bad and "results.csv" in [n for _, n in sums],
   f"SHA256SUMS: {len(sums)} αρχεία, όλα επαληθεύονται")
info = json.load(open(os.path.join(run1, "run_info.json"), encoding="utf-8"))
ok(info["user"] and info["computer"] and info["steps"]["name"] == "orders.yaml"
   and info["steps"]["sha256"] == hashlib.sha256(open("orders.yaml", "rb").read()).hexdigest()
   and info["totals"] == {"OK": 2, "ΣΦΑΛΜΑ": 2} and info["finished"],
   f"run_info: χρήστης, υπολογιστής, αποτυπώματα, σύνολα {info['totals']}")
shots = [n for n in os.listdir(run1) if n.startswith("error_")]
ok(len(shots) >= 3, f"εικόνα σε κάθε σφάλμα (όχι μόνο στα μηνύματα): {shots}")
rep = open(os.path.join(run1, "report.html"), encoding="utf-8").read()
ok("data:image/png;base64" in rep and "5001" in rep and "ΣΦΑΛΜΑ" in rep and "Βήματα" in rep
   and "orders.yaml" in rep, "report.html: σύνοψη, αποτελέσματα, βήματα, ενσωματωμένες εικόνες")
ok(notified and "2 OK" in notified[0][1] and "2 ΣΦΑΛΜΑ" in notified[0][1],
   f"ειδοποίηση των Windows στο τέλος: {notified}")
ok(R.OUT_DIR == "." and not R.STOP.is_set(), "μετά την εκτέλεση: καθαρή κατάσταση")
del Win.capture_as_image                          # πίσω στο «δεν υπάρχει οθόνη»

# ================================================ 2. --resume: χωρίς διπλές καταχωρήσεις
state["fixed"] = True                              # ο χρήστης διόρθωσε τον πελάτη BAD στην εφαρμογή
make_app()
time.sleep(1.1)                                    # νέος φάκελος (άλλο δευτερόλεπτο)
run2 = R.run("orders.yaml", "orders.csv", resume=True)
st2 = [r["Αποτέλεσμα"] for r in rows_of(run2)]
ok(st2 == ["ΠΑΡΑΛΕΙΨΗ", "OK", "ΕΛΕΓΧΟΣ", "ΠΑΡΑΛΕΙΨΗ"], f"--resume: {st2}")
ok([x[1] for x in received] == ["CUST1", "FLAKY", "BAD"],
   f"μόνο η εγγραφή που απέτυχε πριν από την αποθήκευση ξανάτρεξε: {received}")
ok("ελέγξτε στην εφαρμογή" in rows_of(run2)[2]["Μήνυμα"],
   "εγγραφή που απέτυχε στο βήμα αποθήκευσης: ΕΛΕΓΧΟΣ, όχι ξανά καταχώρηση")
make_app()
time.sleep(1.1)
run3 = R.run("orders.yaml", "orders.csv", resume=True)
st3 = [r["Αποτέλεσμα"] for r in rows_of(run3)]
ok(st3 == ["ΠΑΡΑΛΕΙΨΗ", "ΠΑΡΑΛΕΙΨΗ", "ΕΛΕΓΧΟΣ", "ΠΑΡΑΛΕΙΨΗ"] and len(received) == 3,
   f"δεύτερο --resume: τίποτα ξανά: {st3}")
fp_today = rows_of(run1)[0]["Αποτύπωμα"]
ok(fp_today and fp_today == rows_of(run3)[0]["Αποτύπωμα"], "ίδιο αποτύπωμα εγγραφής σε κάθε εκτέλεση")

# ================================================ 3. καμία επανάληψη αν ο καθαρισμός άφησε παράθυρο
state["flaky"] = 0
make_app()
write("noclean.yaml", STEPS.replace('on_error:\n  - click: "Ακύρωση"', 'on_error:\n  - wait: 0'))
write("flaky.csv", "Πελάτης;Ποσότητα\nFLAKY;1\n")
rnc = rows_of(R.run("noclean.yaml", "flaky.csv"))
ok(rnc[0]["Αποτέλεσμα"] == "ΣΦΑΛΜΑ" and rnc[0]["Προσπάθειες"] == "1" and "Δεν ξαναδοκίμασα" in rnc[0]["Μήνυμα"],
   f"έμεινε ανοιχτή η φόρμα: όχι επανάληψη: {rnc[0]['Μήνυμα'][:140]}")

# ================================================ 4. έκτακτη διακοπή
write("stop.yaml", 'app: "Demo ERP"\nsteps:\n  - click: "Νέα"\n  - wait: 5\n  - click: "Ακύρωση"\n'
      'on_error:\n  - click: "Ακύρωση"\n')
write("three.csv", "Α\n1\n2\n3\n")
for trigger, word in ((lambda: setattr(W, "cursor", (0, 0)), "γωνία"),
                      (lambda: W.keys_down.update({0x11, 0x10, 0x7B}), "Ctrl+Shift+F12")):
    make_app()
    threading.Timer(0.7, trigger).start()
    t0 = time.time()
    rs = R.run("stop.yaml", "three.csv")
    took = time.time() - t0
    rr = rows_of(rs)
    info = json.load(open(os.path.join(rs, "run_info.json"), encoding="utf-8"))
    ok(len(rr) == 1 and rr[0]["Αποτέλεσμα"] == "ΔΙΑΚΟΠΗ" and word in rr[0]["Μήνυμα"] and took < 4
       and info["not_run"] == 2, f"διακοπή με {word}: σταμάτησε σε {took:.1f} δευτ., {rr[0]['Μήνυμα']}")
    ok("Ακύρωση" not in [c[0] for c in W.clicks] and any(p.name == "Νέα παραγγελία" for p in W.popups),
       f"μετά τη διακοπή ({word}) δεν πάτησε τίποτα άλλο (ούτε καθαρισμό)")
make_app()
W.cursor = (0, 0)                                   # ήταν ήδη σε γωνία στην αρχή: δεν σταματά
write("quick.yaml", 'app: "Demo ERP"\nsteps:\n  - click: "Νέα"\n  - click: "Ακύρωση"\n')
rq = rows_of(R.run("quick.yaml"))
ok(rq[0]["Αποτέλεσμα"] == "OK", "ποντίκι ήδη σε γωνία στην αρχή: δεν προκαλεί διακοπή")

# ================================================ 5. βήμα-βήμα
make_app()
answers, asked = ["run", "skip", "run", "stop"], []


def fake_ask(what, near=None):
    asked.append(what)
    return answers.pop(0) if answers else "run"
R._ask_step = fake_ask
write("one.csv", "Πελάτης;Ποσότητα\nCUST9;7\n")
n_before = len(received)
rsm = rows_of(R.run("orders.yaml", "one.csv", step=True))
form = next((p for p in W.popups if p.name == "Νέα παραγγελία"), None)
vals = [c.value for c in form.children if c.ctype == "Edit"] if form else None
ok(rsm[0]["Αποτέλεσμα"] == "ΔΙΑΚΟΠΗ" and len(received) == n_before and vals == ["", "7"],
   f"βήμα-βήμα: εκτέλεση / παράλειψη πεδίου / διακοπή πριν την αποθήκευση: {rsm[0]['Αποτέλεσμα']}, πεδία {vals}")
ok(any("Συμπλήρωση «Πελάτης»" in a for a in asked) and "Νέα" in W.outlines and "Αποθήκευση" in W.outlines,
   f"κόκκινο πλαίσιο και ερώτηση πριν από κάθε ενέργεια: {W.outlines}")
ok(not R.STEP_MODE, "το βήμα-βήμα κλείνει στο τέλος της εκτέλεσης")

# ================================================ 6. ανθρώπινη παύση
make_app()
bot = R.Robot("Demo ERP")
bot.reset_baseline()
R.WAIT_AFTER_CLICK = 0.05


def timed(n=4):
    t0 = time.time()
    for _ in range(n):
        bot.do({"click": "Ping"}, {})
    return time.time() - t0
R.HUMAN_PACE = 0.3
slow = timed()
R.HUMAN_PACE = 0
fast = timed()
ok(slow >= 4 * 0.3 * 0.7 and fast < slow - 0.6, f"ανθρώπινη παύση: 4 κλικ σε {slow:.2f} δευτ. (0,3), {fast:.2f} (0)")

# ================================================ 7. έξυπνη αναμονή: ταχύτητα χωρίς απώλεια μηνυμάτων
R.WAIT_AFTER_CLICK, R.QUIET_TIME = 3, 0.5
idle = {"v": True}
R.Robot._input_idle = lambda self: idle["v"] if not callable(idle["v"]) else idle["v"]()


def click_time(step):
    bot.reset_baseline()
    t0 = time.time()
    bot.do(step, {})
    return time.time() - t0
t_smart = click_time({"click": "Ping"})
idle["v"] = None
t_unknown = click_time({"click": "Ping"})
idle["v"] = True
t_saves = click_time({"click": "Ping", "saves": True})
ok(t_smart < 1.2, f"η εφαρμογή επιβεβαιώνει ότι τελείωσε: συνεχίζει σε {t_smart:.2f} δευτ. αντί για 3")
ok(t_unknown >= 2.9, f"δεν μετριέται αν τελείωσε: πλήρης αναμονή ({t_unknown:.2f} δευτ.)")
ok(t_saves >= 2.9, f"βήμα αποθήκευσης: πάντα πλήρης αναμονή ({t_saves:.2f} δευτ.)")
busy_until = time.time() + 1e9
idle["v"] = lambda: time.time() >= busy_until
make_app()
bot = R.Robot("Demo ERP")
bot.reset_baseline()
busy_until = time.time() + 4.0
t0 = time.time()
threading.Timer(3.6, lambda: message("Σφάλμα", "Σφάλμα: η αποθήκευση απέτυχε")).start()
try:
    bot.do({"click": "Ping"}, {})
    caught = False
except R.AppError as e:
    caught = "απέτυχε" in str(e)
ok(caught and time.time() - t0 >= 3.5,
   f"όσο η εφαρμογή δουλεύει, περιμένει πέρα από τα 3 δευτ. και πιάνει το μήνυμα ({time.time() - t0:.1f} δευτ.)")
idle["v"] = True
write("slow.yaml", 'app: "Demo ERP"\nsteps:\n  - click: "Αργό"\n  - fill: {"Σχόλιο": "δοκιμή"}\n'
      'on_error:\n  - keys: "{ESC}"\n')
write("two.csv", "Α\n1\n2\n")
make_app()
rsl = R.run("slow.yaml", "two.csv")
rr = rows_of(rsl)
info = json.load(open(os.path.join(rsl, "run_info.json"), encoding="utf-8"))
ok([r["Αποτέλεσμα"] for r in rr] == ["ΣΦΑΛΜΑ", "ΣΦΑΛΜΑ"] and all("απέρριψε" in r["Μήνυμα"] for r in rr),
   f"μήνυμα που αργεί: δεν χάνεται σε καμία εγγραφή: {[(r['Αποτέλεσμα'], r['Βήμα']) for r in rr]}")
ok(info["notes"] and "smart_wait: false" in info["notes"][0] and rr[1]["Βήμα"].startswith("1. click"),
   "μετά το 1ο καθυστερημένο μήνυμα η έξυπνη αναμονή κλείνει (πλήρης αναμονή, σωστό βήμα)")
ok(R.SMART_WAIT is True and "smart_wait" in open(os.path.join(rsl, "report.html"), encoding="utf-8").read(),
   "η σημείωση γράφεται στην αναφορά· η ρύθμιση επανέρχεται μετά την εκτέλεση")
write("slowsave.yaml", 'app: "Demo ERP"\nsteps:\n  - click: "Νέα"\n  - click: "Αργό"\n'
      '  - click: "Αποθήκευση"\n    saves: true\non_error:\n  - click: "Ακύρωση"\n')
write("cust.csv", "Πελάτης;Ποσότητα\nCUSTX;1\n")
make_app()
n_before = len(received)
rss = rows_of(R.run("slowsave.yaml", "cust.csv"))
ok(rss[0]["Αποτέλεσμα"] == "ΣΦΑΛΜΑ" and rss[0]["Αποθήκευση"] == "όχι" and len(received) == n_before
   and "απέρριψε" in rss[0]["Μήνυμα"] and "Αργό" in rss[0]["Μήνυμα"],
   f"πριν από το βήμα αποθήκευσης ολοκληρώνεται η αναμονή: το καθυστερημένο σφάλμα πιάνεται και δεν "
   f"αποθηκεύεται τίποτα ({rss[0]['Βήμα']}, Αποθήκευση={rss[0]['Αποθήκευση']})")
del R.Robot._input_idle

# ================================================ 8. γραμμή κατάστασης: ανάγνωση μία φορά ανά εκτέλεση
make_app()
R.WAIT_AFTER_CLICK = 0.3
calls = []
orig = W.main.descendants
W.main.descendants = lambda control_type=None, **kw: (calls.append(control_type), orig(control_type))[1]
R.run("quick.yaml", "three.csv")
ok(calls.count("StatusBar") == 1, f"η γραμμή κατάστασης αναζητείται μία φορά, όχι σε κάθε εγγραφή ({calls.count('StatusBar')})")

# ================================================ 9. αρχική οθόνη, απαντήσεις ακύρωσης, κλειδιά YAML
make_app()
W.show(order_form())                                # φόρμα που έμεινε ανοιχτή (π.χ. μετά από διακοπή)
runs_before = len(os.listdir("runs"))
try:
    R.run("orders.yaml", "one.csv")
    nr = ""
except R.NotReady as e:
    nr = str(e)
ok("Νέα παραγγελία" in nr and not W.clicks and len(os.listdir("runs")) == runs_before,
   f"ανοιχτή φόρμα στην αρχή: δεν ξεκινά, δεν πατά τίποτα, δεν φτιάχνει φάκελο ({nr[:70]}…)")
write("nostart.yaml", STEPS.replace('app: "Demo ERP"', 'app: "Demo ERP"\nsettings: {start_check: false}'))
rr = rows_of(R.run("nostart.yaml", "one.csv"))
ok(rr and R.START_CHECK is False, "settings: {start_check: false}: τρέχει και με ανοιχτό παράθυρο")
R.START_CHECK = True


def cancel_form():
    f = Win("Νέα παραγγελία", [], rect=(100, 100, 700, 400))

    def ask(e, b, d):
        q = Win("Ερώτηση", [], rect=(300, 300, 600, 400))
        q.children = [El("Text", "Θέλετε σίγουρα να ακυρώσετε;", (310, 310, 590, 330)),
                      El("Button", "Ναι", (330, 360, 390, 385), on_click=lambda e, b, d: (W.close(q), W.close(f))),
                      El("Button", "Όχι", (420, 360, 480, 385), on_click=lambda e, b, d: W.close(q))]
        W.show(q)
    f.children = [El("Text", "Πελάτης", (110, 120, 190, 140)), El("Edit", "", (200, 120, 400, 140)),
                  El("Button", "Ακύρωση", (320, 350, 420, 380), on_click=ask),
                  El("Button", "Λάθος", (200, 350, 300, 380),
                     on_click=lambda e, b, d: message("Σφάλμα", "Σφάλμα: κάτι πήγε στραβά"))]
    return f


base = ('app: "Demo ERP"\nsteps:\n  - click: "Νέα"\n  - click: "Λάθος"\non_error:\n  - click: "Ακύρωση"\n'
        'answers:\n  "ακυρώσετε": "Ναι"\n')
for extra, want_open, what in (("", True, "χωρίς on_error_answers: «Όχι» (και το answers ΔΕΝ ισχύει στην ακύρωση)"),
                               ('on_error_answers:\n  "Θέλετε σίγουρα να ακυρώσετε": "Ναι"\n', False,
                                "on_error_answers: «Ναι» μόνο στην ερώτηση της ακύρωσης")):
    make_app()
    W.main.children[0].on_click = lambda e, b, d: W.show(cancel_form())
    write("cancel.yaml", base + extra)
    rr = rows_of(R.run("cancel.yaml"))
    still = any(p.name == "Νέα παραγγελία" for p in W.popups)
    ok(rr[0]["Αποτέλεσμα"] == "ΣΦΑΛΜΑ" and still == want_open, f"{what}: η φόρμα {'έμεινε' if still else 'έκλεισε'}")

write("typo.yaml", STEPS.replace("on_error:", "on_eror:"))
make_app()
try:
    R.run("typo.yaml", "one.csv")
    errs = []
except R.DataError as e:
    errs = e.errors
ok(any("on_eror" in e for e in errs) and not W.clicks, "ορθογραφικό λάθος σε κλειδί (on_eror): δεν τρέχει")
ok(not os.path.exists("robot_run.log"), "καμία εντολή δεν αφήνει robot_run.log έξω από τον φάκελο της εκτέλεσης")

# ================================================ 10. αρνητικές δοκιμές (expect_error)
NEG = """app: "Demo ERP"
parameters:
  Customer: {ask: "Customer?"}
  Expected error: {ask: "Expected error (empty = must succeed)?", required: false}
steps:
  - click: "Νέα"
  - wait_for: "Νέα παραγγελία"
  - fill: {"Πελάτης": "${Customer}"}
    expect_error: "${Expected error}"
  - click: "Ακύρωση"
on_error:
  - click: "Ακύρωση"
"""
write("neg.yaml", NEG)
write("neg.csv", "Customer;Expected error\nCUST1;\nBAD;δεν υπάρχει\nCUST2;δεν υπάρχει\nBAD;σύνδεσης\nBAD;\n")
make_app()
state["fixed"] = False
neg_dir = R.run("neg.yaml", "neg.csv")
rr = rows_of(neg_dir)
res = [r["Αποτέλεσμα"] for r in rr]
txt = [" ".join(r.values()) for r in rr]
ok(res[:2] == ["OK", "OK"], f"θετική και αρνητική περίπτωση από την ίδια στήλη: OK, OK ({res[:2]})")
ok(res[2] == "ΣΦΑΛΜΑ" and "δεν εμφανίστηκε" in txt[2], "αναμενόταν σφάλμα αλλά δεν βγήκε: ΣΦΑΛΜΑ")
ok(res[3] == "ΣΦΑΛΜΑ" and "βγήκε άλλο" in txt[3], "βγήκε άλλο σφάλμα από το αναμενόμενο: ΣΦΑΛΜΑ")
ok(res[4] == "ΣΦΑΛΜΑ", "κενό expect_error: το σφάλμα μετράει κανονικά ως ΣΦΑΛΜΑ")
ok(not any(p.name == "Νέα παραγγελία" for p in W.popups), "μετά από όλες τις περιπτώσεις δεν έμεινε φόρμα ανοιχτή")
with open(os.path.join(neg_dir, "robot_run.log"), encoding="utf-8") as f:
    ok("αναμενόμενο σφάλμα" in f.read(), "το αναμενόμενο σφάλμα γράφεται στο αρχείο καταγραφής")

write("slow.yaml", 'app: "Demo ERP"\nsteps:\n  - click: "Αργό"\n    expect_error: "απέρριψε"\n    timeout: 2\n')
make_app()
rr = rows_of(R.run("slow.yaml"))
ok(rr[0]["Αποτέλεσμα"] == "OK", "σφάλμα που αργεί 1 δευτ. πιάνεται με timeout: 2")
bad = ('app: "Demo ERP"\nsteps:\n  - wait_for: "Νέα"\n    expect_error: "x"\n'
       '  - click: "Νέα"\n    expect_error: [1, 2]\n')
errs = R._check_steps(R.yaml.safe_load(bad)["steps"], {}, "steps")
ok(len(errs) == 2 and "wait_for" in errs[0] and "κείμενο" in errs[1],
   "expect_error σε wait_for ή με λίστα: σφάλμα στον έλεγχο")

failed = [m for c, m in results if not c]
print(f"\n{len(results) - len(failed)}/{len(results)} PASS")
sys.exit(1 if failed else 0)
