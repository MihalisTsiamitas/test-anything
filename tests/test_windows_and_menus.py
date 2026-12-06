"""Δοκιμές: μενού, νέα παράθυρα, γκρίζα κουμπιά, κουμπιά που εμφανίζονται, δεξί/διπλό κλικ, μηνύματα."""
import os
import sys
import tempfile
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

R.PAUSE, R.WAIT_AFTER_CLICK, R.WAIT_AFTER_FIELD, R.FIND_TIMEOUT = 0, 0.6, 0.2, 2
R.SCREENSHOT_ON_MESSAGE = False
results = []


def ok(cond, msg):
    results.append((cond, msg))
    print(("PASS " if cond else "FAIL ") + msg)


def fresh(main_children):
    W.__init__()
    W.main = Win("ERP Παραγγελίες", main_children, cls="FNWND3190")
    bot = R.Robot("Παραγγελίες")
    bot.reset_baseline()
    return bot


# ---------------------------------------------------------------- 1. μενού
menu = None


def open_menu(el, button, double):
    global menu
    menu = W.show(Win("", [El("MenuItem", "Εκτύπωση", (10, 40, 120, 60),
                              on_click=lambda e, b, d: W.close(menu)),
                           El("MenuItem", "Αντιγραφή", (10, 60, 120, 80))],
                      cls="#32768", ctype="Menu", rect=(10, 30, 130, 90)))


bot = fresh([El("Button", "Ενέργειες", (10, 10, 80, 30), on_click=open_menu),
             El("Button", "Εκτύπωση παλιά", (200, 10, 280, 30))])
t = time.time()
R.WAIT_AFTER_CLICK = 3
bot.do({"click": "Ενέργειες"}, {})
dt = time.time() - t
R.WAIT_AFTER_CLICK = 0.6
ok(menu.open and menu in W.popups, "το μενού μένει ανοιχτό (δεν θεωρήθηκε μήνυμα)")
ok(dt < 1.5, f"δεν περιμένει μηνύματα όσο είναι ανοιχτό μενού ({dt:.2f}s)")
bot.do({"click": "Εκτύπωση"}, {})
ok(W.clicks[-1][0] == "Εκτύπωση", f"πατήθηκε το «Εκτύπωση» μέσα στο μενού: {W.clicks[-1]}")
ok(not menu.open, "το μενού έκλεισε από το κλικ")

# ---------------------------------------------------------------- 2. φόρμα σε νέο παράθυρο
form = None


def open_form(el, button, double):
    global form
    form = W.show(Win("Νέα παραγγελία", [
        El("Text", "Πελάτης:", (20, 50, 80, 70)), El("Edit", "", (90, 50, 250, 70)),
        El("Text", "Παρατηρήσεις", (20, 80, 80, 100)), El("Edit", "", (90, 80, 250, 100)),
        El("Button", "Αποθήκευση", (20, 200, 100, 220),
           on_click=lambda e, b, d: W.close(form))], cls="#32770"), delay=0.3)


main_field = El("Edit", "", (90, 300, 250, 320))
bot = fresh([El("Button", "Νέα", (10, 10, 60, 30), on_click=open_form),
             El("Text", "Πελάτης", (20, 300, 80, 320)), main_field,
             El("Button", "Αποθήκευση", (100, 10, 180, 30))])
bot.do({"click": "Νέα"}, {})
ok(form is not None and form.open, "η φόρμα δεν έκλεισε σαν μήνυμα")
ok("{ENTER}" not in W.keys and "{ESC}" not in W.keys, f"κανένα Enter/Esc στη φόρμα: {W.keys}")
bot.do({"fill": {"Πελάτης": "CUST001"}}, {})
form_field = form.children[1]
ok(form_field.value == "CUST001" and main_field.value == "",
   f"γράφτηκε στο πεδίο της φόρμας, όχι του κύριου (φόρμα={form_field.value!r}, κύριο={main_field.value!r})")
bot.do({"click": "Αποθήκευση"}, {})
ok(not form.open, "πατήθηκε το «Αποθήκευση» της φόρμας (πάνω παράθυρο), όχι του κύριου")

# ---------------------------------------------------------------- 3. γκρίζο κουμπί
save = El("Button", "Αποθήκευση", (100, 10, 180, 30), enabled=False)


def edit_mode(el, button, double):
    import threading
    threading.Timer(0.7, lambda: setattr(save, "enabled", True)).start()


bot = fresh([El("Button", "Τροποποίηση", (10, 10, 90, 30), on_click=edit_mode), save])
bot.do({"click": "Τροποποίηση"}, {})
W.clicks.clear()
bot.do({"click": "Αποθήκευση"}, {})
ok(W.clicks == [("Αποθήκευση", "left", False, None)],
   f"περίμενε να ενεργοποιηθεί και πάτησε μία φορά: {W.clicks}")

bot = fresh([El("Button", "Αποθήκευση", (100, 10, 180, 30), enabled=False)])
try:
    bot.do({"click": "Αποθήκευση"}, {})
    ok(False, "έπρεπε να αποτύχει (το κουμπί μένει γκρίζο)")
except LookupError as e:
    ok("ανενεργό" in str(e) and not W.clicks, f"σαφές σφάλμα για γκρίζο κουμπί: {e}")

# ---------------------------------------------------------------- 4. κουμπί που εμφανίζεται
hidden = El("Button", "Οριστικοποίηση", (300, 10, 400, 30), visible=False)


def reveal(el, button, double):
    import threading
    threading.Timer(0.8, lambda: setattr(hidden, "visible", True)).start()


bot = fresh([El("TabItem", "Γραμμές", (10, 40, 80, 60), on_click=reveal), hidden])
bot.do({"click": "Γραμμές"}, {})
bot.do({"click": "Οριστικοποίηση"}, {})
ok(W.clicks[-1][0] == "Οριστικοποίηση", "περίμενε να εμφανιστεί το κουμπί και το πάτησε")

# ---------------------------------------------------------------- 5. τα μηνύματα πιάνονται ακόμα
msg = None


def show_msg(el, button, double):
    global msg
    msg = W.show(Win("Σφάλμα", [El("Text", "Ο πελάτης δεν βρέθηκε", (10, 10, 200, 30)),
                                El("Edit", "SQLSTATE 23000 ...", (10, 40, 200, 90), readonly=True),
                                El("Button", "OK", (80, 100, 120, 120),
                                   on_click=lambda e, b, d: W.close(msg))]))


bot = fresh([El("Button", "Αποθήκευση", (10, 10, 90, 30), on_click=show_msg)])
try:
    bot.do({"click": "Αποθήκευση"}, {})
    ok(False, "έπρεπε να βγει σφάλμα")
except R.AppError as e:
    ok("δεν βρέθηκε" in str(e) and not msg.open,
       f"μήνυμα με πεδίο μόνο-ανάγνωσης = μήνυμα, έκλεισε με OK: {e}")

fatal = None


def show_fatal(el, button, double):
    global fatal
    fatal = W.show(Win("Application Execution Error", [
        El("Edit", "Null object reference at line 12", (10, 10, 300, 80)),
        El("Button", "OK", (80, 100, 120, 120), on_click=lambda e, b, d: W.close(fatal))]))


bot = fresh([El("Button", "Αποθήκευση", (10, 10, 90, 30), on_click=show_fatal)])
try:
    bot.do({"click": "Αποθήκευση"}, {})
    ok(False, "έπρεπε να βγει κρίσιμο")
except R.FatalAppError as e:
    ok(True, f"κρίσιμο σφάλμα πιάνεται ακόμα κι αν έχει πεδίο: {str(e)[:60]}")

# ---------------------------------------------------------------- 6. δεξί και διπλό κλικ
bot = fresh([El("ListItem", "ITEM-01", (10, 100, 200, 120))])
W.clicks.clear()
bot.do({"right_click": "ITEM-01"}, {})
bot.do({"double_click": "ITEM-01"}, {})
bot.do({"right_click": [15, 105]}, {})
ok([c[1:3] for c in W.clicks] == [("right", False), ("left", True), ("right", False)],
   f"δεξί/διπλό κλικ: {W.clicks}")

# ---------------------------------------------------------------- 7. expect βλέπει και τη φόρμα
form = None
bot = fresh([El("Button", "Νέα", (10, 10, 60, 30), on_click=open_form)])
bot.do({"click": "Νέα"}, {})
bot.do({"expect": "Νέα παραγγελία"}, {})
ok(True, "expect βρήκε τον τίτλο της φόρμας που άνοιξε")

# ---------------------------------------------------------------- 8. φόρμα που αργεί
form = None


def open_slow_form(el, button, double):
    global form
    form = W.show(Win("Νέα παραγγελία", [
        El("Text", "Πελάτης:", (20, 50, 80, 70)), El("Edit", "", (90, 50, 250, 70))]), delay=1.5)


main_field = El("Edit", "", (90, 300, 250, 320))
bot = fresh([El("Button", "Νέα", (10, 10, 60, 30), on_click=open_slow_form),
             El("Text", "Πελάτης", (20, 300, 80, 320)), main_field])
bot.do({"click": "Νέα"}, {})
bot.do({"wait_for": "Νέα παραγγελία"}, {})
bot.do({"fill": {"Πελάτης": "CUST009"}}, {})
ok(form.children[1].value == "CUST009" and main_field.value == "",
   "wait_for τίτλου: περίμενε την αργή φόρμα και έγραψε μέσα της")
try:
    bot.wait_for("Ανύπαρκτο", timeout=1)
    ok(False, "wait_for έπρεπε να λήξει")
except LookupError as e:
    ok("1 δευτ" in str(e), f"wait_for λήγει με σαφές μήνυμα: {e}")

failed = [m for c, m in results if not c]
print(f"\n{len(results) - len(failed)}/{len(results)} PASS")
sys.exit(1 if failed else 0)
