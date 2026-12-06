"""Δοκιμές: καθολικοί έλεγχοι (επαλήθευση τιμών, παράθυρο μπροστά, κάλυψη, γραμμή κατάστασης, «κολλημένη» εφαρμογή, capture)."""
import csv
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
R.HUMAN_PACE, R.NOTIFY = 0, False      # δοκιμές λογικής: χωρίς ανθρώπινη παύση/ειδοποίηση

R.PAUSE, R.WAIT_AFTER_CLICK, R.WAIT_AFTER_FIELD, R.FIND_TIMEOUT = 0, 0.3, 0.1, 1
R.SCREENSHOT_ON_MESSAGE = False
results = []


def ok(cond, msg):
    results.append((cond, msg))
    print(("PASS " if cond else "FAIL ") + msg)


def fresh(children, **kw):
    W.__init__()
    W.main = Win("ERP Παραγγελίες", children, cls="FNWND3190")
    bot = R.Robot("Παραγγελίες", **kw)
    bot.reset_baseline()
    return bot


def expect_error(fn, words, msg, exc=R.AppError):
    try:
        fn()
        ok(False, msg + " (δεν βγήκε σφάλμα)")
    except exc as e:
        ok(all(w in str(e) for w in words), f"{msg}: {e}")


def form(**field_kw):
    f = El("Edit", "", (100, 50, 300, 70), **field_kw)
    return f, [El("Text", "Πελάτης", (10, 50, 90, 70)), f]


# ---------------------------------------------------------------- σύγκριση τιμών
cases = [("3,5", "3,50", True), ("3.5", "3,50", True), ("1234,5", "1.234,50", True),
         ("10", "100", False), ("05/12/2026", "5/12/2026", True), ("5/12/26", "05/12/2026", True),
         ("CUST001", "CUST001 - Φαρμακείο Χ", True), ("CUST001", "CUST0", False),
         ("Αθήνα", "ΑΘΗΝΑ", True), ("ITEM-01", "ITEM-010", False), ("", "οτιδήποτε", True)]
bad = [(e, a) for e, a, want in cases if R._same_value(e, a) != want]
ok(not bad, f"σύγκριση τιμών (αριθμοί, ημερομηνίες, περιγραφές): λάθη {bad}")

# ---------------------------------------------------------------- 1. επαλήθευση fill
f, kids = form(fmt=lambda t: t.replace(".", ","))           # η εφαρμογή δείχνει 3,50
bot = fresh(kids)
bot.do({"fill": {"Πελάτης": "3.5"}}, {})
ok(bot.checks == [1, 0], f"τιμή με άλλη μορφή αριθμού: επιβεβαιώθηκε {bot.checks}")

f, kids = form(maxlen=5)                                     # κόβει χαρακτήρες
bot = fresh(kids)
expect_error(lambda: bot.do({"fill": {"Πελάτης": "CUST001"}}, {}), ["γράφτηκε", "CUST0"],
             "χαμένοι χαρακτήρες πιάνονται")

f, kids = form(on_tab=lambda el: setattr(el, "value", ""))   # η εφαρμογή σβήνει την τιμή στο Tab
bot = fresh(kids)
expect_error(lambda: bot.do({"fill": {"Πελάτης": "CUST999"}}, {}), ["μετά το Tab"],
             "τιμή που σβήστηκε σιωπηλά πιάνεται")

f, kids = form(on_tab=lambda el: setattr(el, "value", "Φαρμακείο Παπαδόπουλος"))
bot = fresh(kids, no_verify=["Πελάτης"])
bot.do({"fill": {"Πελάτης": "CUST001"}}, {})
ok(bot.checks == [0, 0], "no_verify: πεδίο που δείχνει περιγραφή δεν ελέγχεται")

f, kids = form(readable=False)
bot = fresh(kids)
bot.do({"fill": {"Πελάτης": "CUST001"}}, {})
ok(bot.checks == [0, 1] and bot.unreadable == ["Πελάτης"],
   f"πεδίο που δεν διαβάζεται: δεν αποτυγχάνει, καταγράφεται ({R._checks_text(bot)})")

# ---------------------------------------------------------------- 2. type σε πεδίο με focus
cell = El("Edit", "", (100, 100, 200, 120), maxlen=4)
bot = fresh([cell])
W.focus = cell
expect_error(lambda: bot.do({"type": "${Είδος}"}, {"Είδος": "ITEM-01"}), ["Είδος", "ITEM"],
             "type: λάθος τιμή στο κελί πιάνεται, με το όνομα της παραμέτρου")

# ---------------------------------------------------------------- 3. άλλο παράθυρο μπροστά
f, kids = form()
bot = fresh(kids)
outlook = Win("Outlook - Υπενθύμιση", [], rect=(0, 0, 800, 600))
outlook.pid = 999
W.popups.insert(0, outlook)
bot.do({"fill": {"Πελάτης": "CUST001"}}, {})
ok(f.value == "CUST001" and all(pid == 4242 for pid, _ in W.typed_into),
   "ξένο παράθυρο μπροστά: έφερε την εφαρμογή μπροστά και έγραψε σε αυτήν")

f, kids = form()
bot = fresh(kids)
sticky = Win("Ειδοποίηση συστήματος", [], rect=(0, 0, 800, 600))
sticky.pid, sticky.sticky = 999, True
W.popups.insert(0, sticky)
expect_error(lambda: bot.do({"fill": {"Πελάτης": "CUST001"}}, {}), ["καλύπτεται"],
             "κουμπί/πεδίο που μένει καλυμμένο: δεν πατά σε ξένο παράθυρο")
ok(not W.typed_into, f"τίποτα δεν γράφτηκε στο ξένο παράθυρο: {W.typed_into}")

bot = fresh([El("Button", "Αποθήκευση", (10, 10, 90, 30))])
small = Win("Teams", [], rect=(500, 400, 800, 600))
small.pid, small.sticky = 999, True
W.popups.insert(0, small)
expect_error(lambda: bot.do({"keys": "{F9}"}, {}), ["άλλο παράθυρο"],
             "πλήκτρα όταν μπροστά είναι ξένο παράθυρο: σταματά")

# ---------------------------------------------------------------- 4. γραμμή κατάστασης
status = El("StatusBar", "Έτοιμο", (0, 580, 800, 600))
bot = fresh([El("Button", "Αποθήκευση", (10, 10, 90, 30),
                on_click=lambda e, b, d: setattr(status, "name", "Σφάλμα: ο κωδικός δεν βρέθηκε")),
             status])
expect_error(lambda: bot.do({"click": "Αποθήκευση"}, {}), ["Γραμμή κατάστασης", "δεν βρέθηκε"],
             "σφάλμα στη γραμμή κατάστασης (χωρίς παράθυρο μηνύματος)")

status = El("StatusBar", "Έτοιμο", (0, 580, 800, 600))
bot = fresh([El("Button", "Αποθήκευση", (10, 10, 90, 30),
                on_click=lambda e, b, d: setattr(status, "name", "Η εγγραφή αποθηκεύτηκε")),
             status])
bot.do({"click": "Αποθήκευση"}, {})
bot.do({"expect": "αποθηκεύτηκε"}, {})
ok(True, "μήνυμα επιτυχίας στη γραμμή κατάστασης: το βρίσκει το expect")

# ---------------------------------------------------------------- 5. εφαρμογή που «κολλάει»
hung_until = time.time() + 1.0
R._is_hung = lambda h: time.time() < hung_until
bot = fresh([El("Button", "Αποθήκευση", (10, 10, 90, 30))])
t = time.time()
bot.do({"click": "Αποθήκευση"}, {})
ok(time.time() - t >= 0.9, f"περίμενε όσο η εφαρμογή δεν αποκρινόταν ({time.time() - t:.1f}s)")
R._is_hung, R.HANG_TIMEOUT = (lambda h: True), 1
expect_error(lambda: bot.do({"click": "Αποθήκευση"}, {}), ["δεν αποκρίνεται"],
             "κολλημένη εφαρμογή: κρίσιμο σφάλμα", R.FatalAppError)
R._is_hung, R.HANG_TIMEOUT = (lambda h: False), 60

# ---------------------------------------------------------------- 6. capture / expect_value
number = El("Text", "", (100, 200, 200, 220))
total = El("Edit", "35,00", (100, 230, 200, 250), enabled=False)
total.value = "35,00"


def save(e, b, d):
    threading.Timer(0.3, lambda: setattr(number, "name", "102345")).start()


W.__init__()
W.main = Win("ERP Παραγγελίες", [El("Button", "Αποθήκευση", (10, 10, 90, 30), on_click=save),
                                 El("Text", "Αριθμός:", (10, 200, 90, 220)), number,
                                 El("Text", "Σύνολο", (10, 230, 90, 250)), total],
             cls="FNWND3190")
with open("steps.yaml", "w", encoding="utf-8") as fh:
    fh.write('app: "Παραγγελίες"\nsteps:\n  - expect_value: {"Σύνολο": "35"}\n'
             '  - click: "Αποθήκευση"\n  - capture: {"Αρ. παραγγελίας": "Αριθμός"}\n')
run_dir = R.run("steps.yaml")
rows = list(csv.DictReader(open(os.path.join(run_dir, "results.csv"), encoding="utf-8-sig"), delimiter=";"))
ok(rows[0]["Αποτέλεσμα"] == "OK" and rows[0]["Αρ. παραγγελίας"] == "102345",
   f"capture: ο αριθμός παραγγελίας γράφτηκε στο results.csv: {rows[0]}")
bot = R.Robot("Παραγγελίες")
bot.reset_baseline()
expect_error(lambda: bot.do({"expect_value": {"Σύνολο": "36,00"}}, {}), ["35,00", "36,00"],
             "expect_value: διαφορετική τιμή στην οθόνη πιάνεται")

# ---------------------------------------------------------------- 7. κλικ με εικόνα: όχι πια
bot = fresh([])
expect_error(lambda: bot.do({"click": "koumpi.png"}, {}), ["εικόνα"],
             "κλικ με εικόνα: σαφές μήνυμα ότι δεν υποστηρίζεται", ValueError)

failed = [m for c, m in results if not c]
print(f"\n{len(results) - len(failed)}/{len(results)} PASS")
sys.exit(1 if failed else 0)
