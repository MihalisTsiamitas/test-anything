"""Δοκιμές: ακριβείς εντοπιστές (type/name/id/index/window/>), αποθήκη στοιχείων (@όνομα),
προαιρετικά βήματα και timeout, «Δείξε μου» (inspect --hover), check --live χωρίς κλικ,
Excel .xlsx (ανάγνωση, εκτέλεση, πρότυπο), έλεγχος μορφής βημάτων."""
import contextlib
import csv
import datetime
import io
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

R.PAUSE, R.WAIT_AFTER_CLICK, R.WAIT_AFTER_FIELD, R.FIND_TIMEOUT = 0, 0.2, 0.05, 1
R.HUMAN_PACE, R.NOTIFY, R.SCREENSHOT_ON_MESSAGE = 0, False, False
results = []


def ok(cond, msg):
    results.append((bool(cond), msg))
    print(("PASS " if cond else "FAIL ") + msg)


def write(name, text):
    with open(name, "w", encoding="utf-8") as f:
        f.write(text)


def rows_of(run_dir):
    with open(os.path.join(run_dir, "results.csv"), encoding="utf-8-sig") as f:
        return list(csv.DictReader(f, delimiter=";"))


def raises(fn, word=""):
    try:
        fn()
    except (ValueError, R.DataError) as e:
        return word in str(e)
    return False


# ------------------------------------------------ δοκιμαστική εφαρμογή με διπλά ονόματα
pressed = []


def make_app():
    W.__init__()
    global top_save, lines_save, grid, cust, total, ok_main, dup_a, dup_b
    top_save = El("Button", "Αποθήκευση", (10, 10, 90, 30), aid="btnSaveTop",
                  on_click=lambda e, b, d: pressed.append("πάνω"))
    lines_save = El("Button", "Αποθήκευση", (600, 350, 700, 380), aid="btnSaveLines",
                    on_click=lambda e, b, d: pressed.append("γραμμές"))
    grid = [El("Edit", "", (100 + 120 * i, 150, 210 + 120 * i, 170)) for i in range(3)]
    cust = El("Edit", "", (200, 60, 400, 80))
    total = El("Text", "1.234,50", (520, 60, 600, 80), aid="lblTotal")
    ok_main = El("Button", "OK", (700, 10, 780, 30), on_click=lambda e, b, d: pressed.append("OK κύριο"))
    dup_a = El("Button", "Εκτύπωση", (100, 450, 180, 470), on_click=lambda e, b, d: pressed.append("εκτ1"))
    dup_b = El("Button", "Εκτύπωση", (300, 450, 380, 470), on_click=lambda e, b, d: pressed.append("εκτ2"))
    W.main = Win("Locator ERP", [
        top_save, El("Text", "Πελάτης", (110, 60, 190, 80)), cust,
        El("Text", "Σύνολο", (440, 60, 510, 80)), total, ok_main,
        El("Group", "Γραμμές", (50, 120, 750, 400), children=grid + [lines_save]),
        dup_a, dup_b,
        El("Button", "Ανενεργό", (500, 450, 580, 470), enabled=False),
        El("StatusBar", "Έτοιμο", (0, 560, 800, 580))], cls="FNWND3190")
    pressed.clear()


def settings_popup(delay=0.0):
    p = Win("Ρυθμίσεις", [], rect=(200, 200, 500, 350))
    p.children = [El("Text", "Ρύθμιση", (210, 210, 290, 230)), El("Edit", "", (300, 210, 480, 230)),
                  El("Button", "OK", (300, 300, 380, 330),
                     on_click=lambda e, b, d: (pressed.append("OK ρυθμίσεων"), W.close(p)))]
    W.show(p, delay=delay)
    return p


# ================================================ 1. μορφή εντοπιστή
P = R._parse_locator
ok(P("Αποθήκευση") is None and P("Name:Χ") is None and P("Σημείωση: προσοχή") is None
   and P("@Αποθήκευση") is None, "απλά ονόματα (και «Σημείωση: …») δεν θεωρούνται εντοπιστές")
ok(P("type:Button and name:Αποθήκευση") == [{"type": "Button", "name": "Αποθήκευση"}]
   and P("id:btnSave") == [{"id": "btnSave"}], "type/name/id με and")
ok(P("name:Γραμμές > type:Edit and index:2") == [{"name": "Γραμμές"}, {"type": "Edit", "index": 2}],
   "> = μέσα σε, index αριθμός")
ok(P("window:'Νέα παραγγελία' and name:\"OK και Συνέχεια\"") == [{"window": "Νέα παραγγελία",
                                                                  "name": "OK και Συνέχεια"}],
   "τιμές σε εισαγωγικά (με κενά και «και»)")
ok(raises(lambda: P("type:Button and colour:red"), "colour") and raises(lambda: P("index:0"), "index")
   and raises(lambda: P("name:Α > window:Β"), "window") and raises(lambda: P("name:Α and name:Β"), "δύο φορές"),
   "λάθη εντοπιστή: άγνωστο κλειδί, index 0, window όχι στην αρχή, διπλό κλειδί")

# ================================================ 2. διπλά ονόματα: ακρίβεια
make_app()
bot = R.Robot("Locator ERP")
bot.reset_baseline()
ok(bot.find("Αποθήκευση") is top_save, "απλό όνομα με διπλό: το πρώτο σε σειρά ανάγνωσης (όπως πριν)")
ok(bot.find("id:btnSaveLines") is lines_save, "id: το συγκεκριμένο κουμπί")
ok(bot.find("name:Γραμμές > name:Αποθήκευση") is lines_save, "«Γραμμές > Αποθήκευση»: μέσα στην ομάδα")
ok(bot.find("type:Button and name:Αποθήκευση and index:2") is lines_save
   and bot.find("type:Button and name:Αποθήκευση and index:1") is top_save, "index: 1ο / 2ο σε σειρά ανάγνωσης")
try:
    bot.find("type:Button and name:Αποθήκευση and index:3", timeout=0.2)
    lk = False
except LookupError:
    lk = True
ok(lk, "index:3 με 2 κουμπιά: «Δεν βρέθηκε»")
settings_popup()
bot.check_messages("άνοιγμα", wait=0.1)
ok(bot.find("OK").name == "OK" and bot.find("OK") is not ok_main,
   "απλό «OK»: πρώτα στο πιο πρόσφατο παράθυρο (Ρυθμίσεις)")
ok(bot.find("window:Locator ERP and name:OK") is ok_main, "window: OK του κύριου παραθύρου")
ok(R._name(bot._locate("window:Ρυθμίσεις")) == "Ρυθμίσεις", "σκέτο window: το ίδιο το παράθυρο")
bot.do({"click": "window:Locator ERP and name:OK"}, {})
bot.do({"click": "name:Γραμμές > name:Αποθήκευση"}, {})
ok(pressed == ["OK κύριο", "γραμμές"], f"click με εντοπιστή πατά το σωστό: {pressed}")
bot.do({"click": "OK"}, {})
bot.do({"fill": {"name:Γραμμές > type:Edit and index:2": "7", "name:Πελάτης": "ACME"}}, {})
ok([g.value for g in grid] == ["", "7", ""] and cust.value == "ACME",
   f"fill με εντοπιστή: πεδίο πλέγματος χωρίς όνομα, και ετικέτα -> πεδίο δίπλα ({[g.value for g in grid]}, {cust.value})")
bot.captured = {}
bot.do({"capture": {"Σύνολο": "id:lblTotal", "Σύνολο2": "Σύνολο"}}, {})
ok(bot.captured == {"Σύνολο": "1.234,50", "Σύνολο2": "1.234,50"}, f"capture με id και με ετικέτα: {bot.captured}")

# ================================================ 3. αποθήκη στοιχείων (@όνομα)
write("objects.yaml", 'Αποθήκευση γραμμών: "name:Γραμμές > name:Αποθήκευση"\nΚουμπί θέσης: [300, 20]\n'
      'Ποσότητα 2: "name:Γραμμές > type:Edit and index:2"\n')
write("obj.yaml", 'app: "Locator ERP"\nobjects: [objects.yaml, {Πελάτης: "name:Πελάτης"}]\nsteps:\n'
      '  - click: "@αποθήκευση γραμμών"\n  - click: "@Κουμπί θέσης"\n'
      '  - fill: {"@Πελάτης": "${Πελάτης}", "@Ποσότητα 2": "${Ποσότητα}"}\n')
write("obj.csv", "Πελάτης;Ποσότητα\nΒΗΤΑ;12\n")
make_app()
rr = rows_of(R.run("obj.yaml", "obj.csv"))
ok(rr[0]["Αποτέλεσμα"] == "OK" and pressed == ["γραμμές"] and cust.value == "ΒΗΤΑ" and grid[1].value == "12",
   f"objects από αρχείο + inline, @όνομα χωρίς κεφαλαία/τόνους-ευαισθησία: {rr[0]['Αποτέλεσμα']} {pressed}")
ok(any(c[3] == (300, 20) for c in W.clicks), "αντικείμενο με θέση [x, y]: κλικ στη θέση")
write("bad_obj.yaml", 'app: "Locator ERP"\nobjects: objects.yaml\nsteps:\n  - click: "@Λάθος όνομα"\n'
      '  - fill: {"@Κουμπί θέσης": "1"}\n')
make_app()
try:
    R.run("bad_obj.yaml", "obj.csv")
    errs = []
except R.DataError as e:
    errs = e.errors
ok(len(errs) == 2 and "Λάθος όνομα" in errs[0] and "θέση [x, y]" in errs[1] and not W.clicks,
   f"άγνωστο @όνομα και θέση σε fill: ΔΕΝ ΕΤΡΕΞΕ καθόλου ({len(errs)} προβλήματα)")
write("missing_obj.yaml", 'app: "Locator ERP"\nobjects: den_yparxei.yaml\nsteps:\n  - click: "OK"\n')
ok(raises(lambda: R.check("missing_obj.yaml"), "den_yparxei"), "αρχείο objects που λείπει: καθαρό μήνυμα")

# ================================================ 4. προαιρετικά βήματα, timeout ανά βήμα
R.OPTIONAL_TIMEOUT, R.FIND_TIMEOUT = 0.6, 5
make_app()
bot = R.Robot("Locator ERP")
bot.reset_baseline()
t0 = time.time()
bot.do({"click": "Υπενθύμιση", "optional": True}, {})
t_opt = time.time() - t0
ok(t_opt < 1.2, f"προαιρετικό που δεν εμφανίστηκε: παραλείπεται σε {t_opt:.1f} δευτ. (όχι 5)")
settings_popup(delay=0.3)
bot.do({"click": "Ρύθμιση", "optional": True}, {})
ok(any(c[0] == "Ρύθμιση" for c in W.clicks), "προαιρετικό που εμφανίζεται λίγο αργότερα: πατιέται")
t0 = time.time()
try:
    bot.do({"click": "Ανύπαρκτο", "timeout": 0.4}, {})
    lk = False
except LookupError:
    lk = True
ok(lk and time.time() - t0 < 1.2, f"timeout: 0.4 στο βήμα: σφάλμα σε {time.time() - t0:.1f} δευτ.")
ok(bot.step_timeout is None, "το timeout του βήματος δεν περνά στο επόμενο βήμα")
log_out = [x[4] for x in bot.step_log]
ok(any("προαιρετικό" in x for x in log_out), f"το ημερολόγιο βημάτων γράφει την παράλειψη: {log_out}")
R.FIND_TIMEOUT = 1

# ================================================ 5. «Δείξε μου» (inspect --hover)
make_app()
W.cursor = (650, 365)                                     # πάνω στο 2ο «Αποθήκευση»
moves = [(0.5, (340, 460)), (1.0, (205, 160)), (1.5, (300, 70))]
for t, pos in moves:
    threading.Timer(t, lambda p=pos: setattr(W, "cursor", p)).start()
buf = io.StringIO()
with contextlib.redirect_stdout(buf):
    shown = R.hover("Locator ERP", seconds=2.2)
txt = "\n".join(shown)
ok(len(shown) == 4, f"«Δείξε μου»: ένα στοιχείο κάθε φορά που αλλάζει (4): {len(shown)}")
ok('click: "id:btnSaveLines"' in shown[0], f"διπλό «Αποθήκευση»: προτείνει το id: {shown[0].splitlines()[-1]}")
ok("index:2" in shown[1] and "Εκτύπωση" in shown[1], f"διπλό χωρίς id: index:2: {shown[1].splitlines()[-1]}")
ok(all(x.count("click:") + x.count("fill:") == 1 for x in shown), "κάθε στοιχείο έχει ακριβώς μία πρόταση για το YAML")
ok('fill: {"name:Γραμμές > type:Edit and index:1": "..."}' in shown[2] and "window:" not in shown[2],
   f"πεδίο πλέγματος χωρίς ετικέτα: μέσα στην ομάδα, χωρίς τίτλο παραθύρου: {shown[2].splitlines()[-1]}")
ok('fill: {"Πελάτης": "..."}' in shown[3], f"πεδίο με ετικέτα: {shown[3].splitlines()[-1]}")
ok("Αποθήκευση" in W.outlines and os.path.exists("hover.txt") and "btnSaveLines" in open("hover.txt", encoding="utf-8").read(),
   "κόκκινο πλαίσιο στο στοιχείο και hover.txt")
ok(not pressed and not W.keys, "το «Δείξε μου» δεν πατά και δεν πληκτρολογεί τίποτα")
bot = R.Robot("Locator ERP")
bot.reset_baseline()
for el in (top_save, lines_save, dup_a, dup_b, grid[0], grid[2], cust, total):
    s = R.suggest_locator(bot, el)
    got = bot._locate_field(s) if R._ctype(el) == "Edit" else bot._locate(s)
    if not R._same_el(got, el):
        ok(False, f"suggest_locator: η πρόταση {s!r} δεν βρίσκει το ίδιο στοιχείο")
        break
else:
    ok(True, "suggest_locator: κάθε πρόταση επαληθεύεται ότι βρίσκει ακριβώς το ίδιο στοιχείο (8 στοιχεία)")

# ================================================ 6. check --live (χωρίς κλικ, χωρίς πληκτρολόγηση)
write("live.yaml", 'app: "Locator ERP"\nobjects: objects.yaml\nparameters:\n  Πελάτης: {ask: "Πελάτης;"}\n'
      'steps:\n  - click: "Αποθήκευση"\n  - click: "id:btnSaveLines"\n  - fill: {"Πελάτης": "${Πελάτης}"}\n'
      '  - click: "Κουμπί φόρμας"\n  - wait_for: "Νέα παραγγελία"\n  - click: "Ανενεργό"\n'
      '  - capture: {"Σύνολο": "id:lblTotal"}\n  - click: "@Κουμπί θέσης"\n'
      '  - click: "Υπενθύμιση"\n    optional: true\n')
write("live.csv", "Πελάτης\nACME\n")
make_app()
before = (list(W.clicks), list(W.keys), cust.value)
buf = io.StringIO()
with contextlib.redirect_stdout(buf):
    good = R.check("live.yaml", "live.csv", live=True)
    cfg, rows, recs = R._load("live.yaml", "live.csv")
    counts = R.check_live(cfg, R.validate(cfg, rows, recs)[0])
out = buf.getvalue()
ok(good and counts == {"ok": 4, "missing": 3, "dup": 1, "disabled": 1}, f"check --live: {counts}")
ok("ΔΙΠΛΟ: 2" in out and "<- θα χρησιμοποιηθεί" in out and '"id:btnSaveTop"' in out and '"id:btnSaveLines"' in out,
   "διπλό όνομα: δείχνει τους ακριβείς εντοπιστές και ποιο θα πατηθεί")
ok("ΑΝΕΝΕΡΓΟ ΤΩΡΑ" in out and "προαιρετικό βήμα" in out and "θα το περιμένει" in out,
   "ανενεργό, προαιρετικό και wait_for εξηγούνται")
ok((list(W.clicks), list(W.keys), cust.value) == before and not pressed,
   "check --live: κανένα κλικ, καμία πληκτρολόγηση")

# ================================================ 7. Excel .xlsx
import openpyxl  # noqa: E402
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Παραγγελίες"
ws.append([])                                              # κενή πρώτη γραμμή
ws.append(["Πελάτης", "Ημερομηνία", "Ποσότητα", "Τιμή", "Κωδικός", "Επείγον"])
ws.append(["ACME", datetime.datetime(2026, 12, 5), 3.0, 2.5, "007", True])
ws.append([None, None, None, None, None, None])           # κενή γραμμή στη μέση
ws.append(["ΒΗΤΑ", datetime.datetime(2026, 1, 2, 14, 30), 10, 0.1 + 0.2, "0100", False])
ws2 = wb.create_sheet("Δεύτερο")
ws2.append(["Πελάτης", "Ποσότητα"])
ws2.append(["ΓΑΜΜΑ", 4])
wb.save("data.xlsx")
rows = R._read_rows("data.xlsx")
ok(len(rows) == 2 and rows[0] == {"Πελάτης": "ACME", "Ημερομηνία": "05/12/2026", "Ποσότητα": "3", "Τιμή": "2.5",
                                  "Κωδικός": "007", "Επείγον": "ΝΑΙ"},
   f"xlsx: ημερομηνία, 3 (όχι 3.0), μηδενικά μπροστά, ΝΑΙ/ΟΧΙ: {rows[0]}")
ok(rows[1]["Ημερομηνία"] == "02/01/2026 14:30" and rows[1]["Τιμή"] == "0.3",
   f"xlsx: ώρα και 0.1+0.2 = 0.3 (όχι 0.30000000000000004): {rows[1]['Ημερομηνία']}, {rows[1]['Τιμή']}")
ok(R._read_rows("data.xlsx", "Δεύτερο") == [{"Πελάτης": "ΓΑΜΜΑ", "Ποσότητα": "4"}], "xlsx: άλλο φύλλο (--sheet)")
ok(raises(lambda: R._read_rows("data.xlsx", "Λάθος"), "Παραγγελίες") and raises(lambda: R._read_rows("x.xls"), ".xlsx"),
   "xlsx: φύλλο που δεν υπάρχει (δείχνει τα φύλλα), παλιό .xls: καθαρό μήνυμα")
wb = openpyxl.Workbook()
wb.active.append(["Πελάτης", "Πελάτης"])
wb.active.append(["Α", "Β"])
wb.save("dup.xlsx")
ok(raises(lambda: R._read_rows("dup.xlsx"), "διπλές"), "xlsx: διπλή στήλη: σφάλμα αντί για σιωπηλή απώλεια")
write("xl.yaml", 'app: "Locator ERP"\nparameters:\n  Πελάτης: {ask: "Πελάτης;"}\n'
      '  Ποσότητα: {ask: "Ποσότητα;", type: number}\nsteps:\n'
      '  - fill: {"Πελάτης": "${Πελάτης}", "name:Γραμμές > type:Edit and index:1": "${Ποσότητα}"}\n')
make_app()
rr = rows_of(R.run("xl.yaml", "data.xlsx", sheet="Δεύτερο"))
ok(rr[0]["Αποτέλεσμα"] == "OK" and cust.value == "ΓΑΜΜΑ" and grid[0].value == "4",
   f"run με Excel και --sheet: {rr[0]['Αποτέλεσμα']}, {cust.value}, {grid[0].value}")
write("xl2.yaml", open("xl.yaml", encoding="utf-8").read().replace("parameters:", "sheet: Δεύτερο\nparameters:"))
make_app()
rr = rows_of(R.run("xl2.yaml", "data.xlsx"))
ok(rr[0]["Αποτέλεσμα"] == "OK" and cust.value == "ΓΑΜΜΑ", "φύλλο από το YAML (sheet:)")
with contextlib.redirect_stdout(io.StringIO()):
    R.template("xl.yaml", "t.xlsx", xlsx=True)
tw = openpyxl.load_workbook("t.xlsx").active
ok([c.value for c in tw[1]] == ["Πελάτης", "Ποσότητα"] and tw.cell(2, 1).number_format == "@"
   and tw.cell(2, 2).number_format != "@" and tw.freeze_panes == "A2",
   "template --xlsx: κεφαλίδα, στήλες κειμένου ως «Κείμενο» (κρατούν το 007), αριθμοί ως αριθμοί")

# ================================================ 8. έλεγχος μορφής βημάτων πριν από την εκτέλεση
C = R._check_steps
ok(any("optinal" in e for e in C([{"click": "OK", "optinal": True}], {})), "ορθογραφικό λάθος σε επιλογή: πιάνεται")
ok(any("ΜΙΑ" in e for e in C([{"click": "OK", "fill": {"Α": "1"}}], {})), "δύο ενέργειες σε ένα βήμα: πιάνεται")
ok(any("colour" in e for e in C([{"click": "type:Button and colour:red"}], {})), "λάθος εντοπιστής: πιάνεται")
ok(any("timeout" in e for e in C([{"click": "OK", "timeout": "λίγο"}], {})), "timeout χωρίς αριθμό: πιάνεται")
ok(any("for_each_line" in e for e in C([{"for_each_line": [{"click": "@Χ"}]}], {})),
   "λάθη μέσα σε for_each_line: πιάνονται με σωστή θέση")
ok(C([{"click": "OK", "optional": True, "timeout": 2}, {"click": "Αποθήκευση", "saves": True},
      {"fill": {"${Στήλη}": "1"}}], {}) == [], "σωστά βήματα: κανένα πρόβλημα")

failed = [m for c, m in results if not c]
print(f"\n{len(results) - len(failed)}/{len(results)} PASS")
sys.exit(1 if failed else 0)
