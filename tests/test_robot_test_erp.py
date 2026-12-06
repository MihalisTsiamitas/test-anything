"""Δοκιμή: το σενάριο της δοκιμής Windows (windows/steps.yaml + data.csv) πάνω σε ΠΡΟΣΟΜΟΙΩΣΗ της
εφαρμογής «Robot Test ERP»: μενού, παράθυρο που αργεί, πεδία, γραμμές με Tab, γκρίζο κουμπί,
μηνύματα, γραμμή κατάστασης, capture, ακύρωση μετά από σφάλμα. Ελέγχει ότι το YAML και οι
αναμενόμενες τιμές της πραγματικής δοκιμής είναι σωστά, χωρίς Windows."""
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
work = tempfile.mkdtemp()
for f in ("steps.yaml", "data.csv"):
    shutil.copy(os.path.join(HERE, "windows", f), work)
os.chdir(work)
sys.path.insert(0, sys.argv[1] if len(sys.argv) > 1 else fakes.SCRIPTS)
import testanything as R  # noqa: E402
R.HUMAN_PACE, R.NOTIFY = 0, False      # δοκιμές λογικής: χωρίς ανθρώπινη παύση/ειδοποίηση

R.PAUSE, R.WAIT_AFTER_FIELD, R.FIND_TIMEOUT, R.SCREENSHOT_ON_MESSAGE = 0, 0.1, 3, False
results, received, state = [], [], {"next": 5001}


def ok(cond, msg):
    results.append((bool(cond), msg))
    print(("PASS " if cond else "FAIL ") + msg)


# ------------------------------------------------ η εφαρμογή (ίδια λογική με το test_app.ps1)
def message(title, text, after=None):
    box = Win(title, [], rect=(200, 200, 500, 320))

    def press(e, b, d):
        W.close(box)
        if after:
            after()
    box.children = [El("Text", text, (210, 210, 490, 230)), El("Button", "OK", (320, 280, 380, 300),
                                                                on_click=press)]
    W.show(box)


def order_form():
    rows = []                                  # [[Είδος, Ποσότητα, Τιμή], ...]
    f = Win("Νέα παραγγελία", [], rect=(140, 150, 700, 460))
    save = El("Button", "Αποθήκευση", (160, 410, 270, 440), enabled=False)

    def cell(r, c):
        def store(text):
            while len(rows) <= r:
                rows.append(["", "", ""])
            rows[r][c] = text
            return text
        def nxt(el):                           # Tab: επόμενο κελί, μετά την 3η στήλη επόμενη γραμμή
            W.focus = cell(r + (c == 2), (c + 1) % 3)
        e = El("Edit", "", (160 + 170 * c, 240 + 22 * min(r, 4), 320 + 170 * c, 260 + 22 * min(r, 4)),
               fmt=store, on_tab=nxt)
        return e

    def cust_text(t):
        save.enabled = bool(t.strip())
        return t.upper()
    cust = El("Edit", "", (270, 168, 430, 188), fmt=cust_text)
    date = El("Edit", "", (270, 200, 390, 220), on_tab=lambda el: setattr(W, "focus", cell(0, 0)))
    cust.on_tab = lambda el: setattr(W, "focus", date)

    def do_save(e, b, d):
        if cust.value.strip() not in ("CUST001", "CUST002", "CUST003"):
            return message("Σφάλμα", f"Ο πελάτης {cust.value} δεν βρέθηκε.")
        lines = [r for r in rows if any(x.strip() for x in r)]
        no = state["next"]
        state["next"] += 1
        received.extend((str(no), cust.value, date.value, *ln) for ln in lines)
        last.name = str(no)
        status.name = f"Αποθηκεύτηκε η {no} ({len(lines)} γραμμές)"
        message("Πληροφορία", f"Η παραγγελία {no} καταχωρήθηκε.", after=lambda: W.close(f))
    save.on_click = do_save
    f.children = [El("Text", "Πελάτης", (160, 172, 220, 188)), cust,
                  El("Text", "Ημερομηνία", (160, 204, 240, 220)), date,
                  El("Table", "", (160, 240, 680, 390)), save,
                  El("Button", "Ακύρωση", (280, 410, 390, 440), on_click=lambda e, b, d: W.close(f))]
    return f


def open_menu(e, b, d):
    menu = Win("", [], cls="WindowsForms10.Window.808", ctype="Menu", rect=(60, 110, 220, 140))
    menu.children = [El("MenuItem", "Νέα παραγγελία", (62, 112, 218, 136),
                        on_click=lambda e, b, d: (W.close(menu), W.show(order_form(), delay=1.0)))]
    W.show(menu)


last = El("Text", "-", (280, 160, 330, 180))
status = El("StatusBar", "Έτοιμο", (60, 280, 580, 300))
W.main = Win("Robot Test ERP", [El("MenuItem", "Ενέργειες", (62, 88, 140, 108), on_click=open_menu),
                                El("Text", "Τελευταία παραγγελία:", (80, 160, 240, 180)), last, status],
             cls="WindowsForms10.Window.8", rect=(60, 60, 600, 300))

run_dir = R.run("steps.yaml", "data.csv")

# ------------------------------------------------ ίδιοι έλεγχοι με τη δοκιμή Windows
rows = list(csv.DictReader(open(os.path.join(run_dir, "results.csv"), encoding="utf-8-sig"), delimiter=";"))
ok([r["Αποτέλεσμα"] for r in rows] == ["OK", "OK", "ΣΦΑΛΜΑ"],
   f"αποτελέσματα: {[(r['Αποτέλεσμα'], r['Βήμα'], r['Μήνυμα'][:80]) for r in rows]}")
ok([r["Γραμμές"] for r in rows] == ["8", "2", "1"], "8 + 2 + 1 γραμμές")
ok("δεν βρέθηκε" in rows[2]["Μήνυμα"], "ο άγνωστος πελάτης: ΣΦΑΛΜΑ με το μήνυμα της εφαρμογής")
ok([r["Order no"] for r in rows[:2]] == ["5001", "5002"], "capture: 5001, 5002")
ok(rows[0]["Επαλήθευση"].startswith("24 τιμές"), f"επαλήθευση (2 πεδία + 8 είδη + 8 ποσότητες + 6 τιμές): {rows[0]['Επαλήθευση']}")
ok(not W.popups, f"κανένα παράθυρο δεν έμεινε ανοιχτό (η ακύρωση έκλεισε τη φόρμα): {W.popups}")
cfg, drows, records = R._load("steps.yaml", "data.csv")
recs, _ = R.validate(cfg, drows, records)
for i, no in ((0, "5001"), (1, "5002")):
    want = [(no, recs[i][0]["Customer"], recs[i][0]["Date"], ln["Item"], ln["Quantity"],
             ln["Price"]) for ln in recs[i]]
    have = [r for r in received if r[0] == no]
    ok(want == have, f"παραγγελία {no}: η εφαρμογή παρέλαβε ακριβώς τις {len(want)} γραμμές"
       + ("" if want == have else f"\n   ήθελα {want}\n   πήρα  {have}"))
ok(len({r[0] for r in received}) == 2, "αποθηκεύτηκαν μόνο οι 2 σωστές παραγγελίες")

failed = [m for c, m in results if not c]
print(f"\n{len(results) - len(failed)}/{len(results)} PASS")
sys.exit(1 if failed else 0)
