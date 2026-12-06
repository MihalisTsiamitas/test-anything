"""Δοκιμή: τα παραδείγματα του skill (παράμετροι, check, template, παραγγελίες 8 + 2 γραμμών, μηνύματα,
δοκιμή με θετικές και αρνητικές περιπτώσεις)."""
import csv
import os
import shutil
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fakes  # noqa: E402
from fakes import El, Win, W  # noqa: E402

fakes.install()
SKILL = sys.argv[1] if len(sys.argv) > 1 else fakes.SKILL
tmp = tempfile.mkdtemp()
for f in ("steps_example.yaml", "data_example.csv", "test_example.yaml", "test_data_example.csv"):
    shutil.copy(os.path.join(SKILL, "examples", f), tmp)
os.chdir(tmp)
sys.path.insert(0, os.path.join(SKILL, "scripts"))
import testanything as R  # noqa: E402
R.HUMAN_PACE, R.NOTIFY = 0, False      # δοκιμές λογικής: χωρίς ανθρώπινη παύση/ειδοποίηση

R.PAUSE, R.WAIT_AFTER_CLICK, R.WAIT_AFTER_FIELD, R.FIND_TIMEOUT = 0, 0.3, 0.1, 1
R.SCREENSHOT_ON_MESSAGE = False
ok_check = R.check("steps_example.yaml", "data_example.csv")
R.template("steps_example.yaml")

msg = None


def saved(e, b, d):
    global msg
    msg = W.show(Win("Πληροφορία", [El("Text", "Η παραγγελία καταχωρήθηκε", (10, 10, 200, 30)),
                                    El("Button", "OK", (50, 50, 90, 70),
                                       on_click=lambda e, b, d: W.close(msg))]))


cust, date = El("Edit", "", (100, 50, 300, 70)), El("Edit", "", (100, 80, 300, 100))
W.main = Win("ERP Παραγγελίες", [
    El("Button", "Νέα", (10, 10, 60, 30)),
    El("Text", "Πελάτης", (10, 50, 90, 70)), cust,
    El("Text", "Ημερομηνία", (10, 80, 90, 100)), date,
    El("Button", "Αποθήκευση", (100, 10, 200, 30), on_click=saved)], cls="FNWND3190")
run_dir = R.run("steps_example.yaml", "data_example.csv")
rows = list(csv.DictReader(open(os.path.join(run_dir, "results.csv"), encoding="utf-8-sig"), delimiter=";"))
# ---- examples/test_example.yaml: δοκιμή χωρίς αποθήκευση, θετικές και αρνητικές περιπτώσεις
ok_check2 = R.check("test_example.yaml", "test_data_example.csv")
asked = []


def invoice_form():
    f = Win("Νέο τιμολόγιο", [], rect=(100, 100, 600, 400))
    amount, vat, total = (El("Edit", "", (200, y, 400, y + 20)) for y in (120, 160, 200))

    def amount_tab(el):
        if float(el.value.replace(",", ".")) <= 0:
            box = Win("Σφάλμα", [], rect=(300, 300, 600, 400))
            box.children = [El("Text", "Σφάλμα: το ποσό πρέπει να είναι θετικό", (310, 310, 590, 330)),
                            El("Button", "OK", (420, 360, 480, 385), on_click=lambda e, b, d: W.close(box))]
            W.show(box)
        W.focus = vat

    def vat_tab(el):
        a = float(amount.value.replace(",", "."))
        total.value = f"{a * (1 + float(el.value) / 100):.2f}".replace(".", ",")
    amount.on_tab, vat.on_tab = amount_tab, vat_tab

    def close(e, b, d):
        q = Win("Ερώτηση", [], rect=(300, 300, 600, 400))

        def answer(name):
            asked.append(name)
            W.close(q)
            W.close(f)
        q.children = [El("Text", "Να αποθηκευτούν οι αλλαγές;", (310, 310, 590, 330)),
                      El("Button", "Ναι", (330, 360, 390, 385), on_click=lambda e, b, d: answer("Ναι")),
                      El("Button", "Όχι", (420, 360, 480, 385), on_click=lambda e, b, d: answer("Όχι"))]
        W.show(q)
    f.children = [El("Text", "Ποσό", (110, 120, 190, 140)), amount,
                  El("Text", "ΦΠΑ %", (110, 160, 190, 180)), vat,
                  El("Text", "Σύνολο", (110, 200, 190, 220)), total,
                  El("Button", "Κλείσιμο", (320, 350, 420, 380), on_click=close)]
    return f


W.__init__()
W.main = Win("Τιμολόγηση", [El("Button", "Νέο", (10, 10, 60, 30), on_click=lambda e, b, d: W.show(invoice_form()))])
rows2 = list(csv.DictReader(open(os.path.join(R.run("test_example.yaml", "test_data_example.csv"), "results.csv"),
                                 encoding="utf-8-sig"), delimiter=";"))

res = [(ok_check, "check στα παραδείγματα"),
       (ok_check2, "check στο παράδειγμα δοκιμής"),
       ([r["Αποτέλεσμα"] for r in rows2] == ["OK", "OK", "OK"] and asked == ["Όχι"] * 3 and not W.popups,
        f"παράδειγμα δοκιμής: 2 θετικές + 1 αρνητική περίπτωση OK, καμία αποθήκευση "
        f"({[(r['Αποτέλεσμα'], r['Μήνυμα'][:40]) for r in rows2]}, απαντήσεις {asked})"),
       (os.path.exists("data_template.csv"), "template"),
       ([r["Αποτέλεσμα"] for r in rows] == ["OK", "OK"], f"run: {[(r['Αποτέλεσμα'], r['Μήνυμα']) for r in rows]}"),
       ([r["Γραμμές"] for r in rows] == ["8", "2"], "8 + 2 γραμμές παραγγελίας"),
       (cust.value == "CUST002", f"τελευταίος πελάτης: {cust.value}")]
for c, m in res:
    print(("PASS " if c else "FAIL ") + m)
sys.exit(0 if all(c for c, _ in res) else 1)
