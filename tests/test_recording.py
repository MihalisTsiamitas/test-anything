"""Δοκιμή: καταγραφή (ψεύτικο ποντίκι/πληκτρολόγιο) -> πρόχειρο YAML -> επανάληψη από το ρομπότ."""
import json
import os
import sys
import tempfile
import threading
import time
import types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fakes  # noqa: E402
from fakes import El, Win, W  # noqa: E402

fakes.install()


# ------------------------------------------------ ψεύτικα win32gui / win32process / pynput / IUIA
def top_at(x, y):
    for w in W.popups + [W.main]:
        if w.r.left <= x < w.r.right and w.r.top <= y < w.r.bottom:
            return w.handle
    return 0


g = types.ModuleType("win32gui")
g.WindowFromPoint = lambda p: top_at(*p)
g.GetAncestor = lambda h, flag: h
g.GetForegroundWindow = lambda: (W.popups[0] if W.popups else W.main).handle
wp = types.ModuleType("win32process")
wp.GetWindowThreadProcessId = lambda h: (1, 4242)


class K:
    pass


class _Key:
    def __init__(self, name):
        self.name = name

    def __repr__(self):
        return f"Key.{self.name}"


for n in ("tab enter esc backspace delete up down left right home end page_up page_down insert "
          "ctrl ctrl_l ctrl_r shift shift_l shift_r alt alt_l alt_r alt_gr space").split() + \
        [f"f{i}" for i in range(1, 25)]:
    setattr(K, n, _Key(n))


class KeyCode:
    def __init__(self, ch):
        self.char, self.vk = ch, ord(ch.upper()) if ch.isascii() else None


LISTENERS = {}


class KListener:
    def __init__(self, on_press=None, on_release=None):
        LISTENERS["press"], LISTENERS["release"] = on_press, on_release

    def start(self):
        pass

    def stop(self):
        pass


class MListener:
    def __init__(self, on_click=None, on_scroll=None):
        LISTENERS["click"] = on_click

    def start(self):
        threading.Thread(target=scenario, daemon=True).start()

    def stop(self):
        pass


pk = types.ModuleType("pynput.keyboard")
pk.Key, pk.Listener = K, KListener
pm = types.ModuleType("pynput.mouse")
pm.Listener = MListener
pn = types.ModuleType("pynput")
pn.keyboard, pn.mouse = pk, pm


class IUIA:
    iuia = types.SimpleNamespace(GetFocusedElement=lambda: W.focus)


uw = types.ModuleType("pywinauto.controls.uiawrapper")
uw.UIAWrapper = lambda x: x
ud = types.ModuleType("pywinauto.uia_defines")
ud.IUIA = IUIA
ue = types.ModuleType("pywinauto.uia_element_info")
ue.UIAElementInfo = lambda x: x
sys.modules.update({"win32gui": g, "win32process": wp, "pynput": pn, "pynput.keyboard": pk,
                    "pynput.mouse": pm, "pywinauto.controls": types.ModuleType("pywinauto.controls"),
                    "pywinauto.controls.uiawrapper": uw, "pywinauto.uia_defines": ud,
                    "pywinauto.uia_element_info": ue})

os.chdir(tempfile.mkdtemp())
sys.path.insert(0, sys.argv[1] if len(sys.argv) > 1 else fakes.SCRIPTS)
import testanything as R  # noqa: E402
R.HUMAN_PACE, R.NOTIFY = 0, False      # δοκιμές λογικής: χωρίς ανθρώπινη παύση/ειδοποίηση


# ------------------------------------------------ η εφαρμογή
def close(w):
    return lambda e, b, d: W.close(w)


menu = Win("", [], cls="#32768", ctype="Menu", rect=(10, 30, 130, 90))
menu.children = [El("MenuItem", "Εκτύπωση", (10, 40, 120, 60), on_click=close(menu))]
form = Win("Νέα παραγγελία", [], rect=(300, 100, 700, 400))
form.children = [El("Text", "Πελάτης:", (320, 150, 380, 170)), El("Edit", "", (390, 150, 600, 170)),
                 El("Button", "Αποθήκευση", (320, 350, 420, 380), on_click=close(form))]
ctx = Win("", [], cls="#32768", ctype="Menu", rect=(50, 210, 160, 260))
ctx.children = [El("MenuItem", "Διαγραφή", (50, 220, 150, 240), on_click=close(ctx))]
msg = Win("Ερώτηση", [], rect=(250, 250, 500, 350))
msg.children = [El("Text", "Να αποθηκευτεί η παραγγελία;", (260, 260, 490, 280)),
                El("Button", "Ναι", (300, 310, 350, 330), on_click=close(msg)),
                El("Button", "Όχι", (360, 310, 410, 330), on_click=close(msg))]

W.main = Win("ERP Παραγγελίες", [
    El("Button", "Ενέργειες", (10, 10, 80, 30), on_click=lambda e, b, d: W.show(menu)),
    El("Button", "Νέα", (90, 10, 140, 30), on_click=lambda e, b, d: W.show(form, delay=0.3)),
    El("ListItem", "ITEM-01", (10, 200, 200, 220),
       on_click=lambda e, b, d: W.show(ctx) if b == "right" else None),
    El("ListItem", "CUST002", (10, 230, 200, 250)),
    El("Button", "Αποθήκευση", (150, 10, 240, 30), on_click=lambda e, b, d: W.show(msg)),
], cls="FNWND3190", rect=(0, 0, 800, 600))

LEFT, RIGHT = "Button.left", "Button.right"


def click(x, y, button=LEFT, gap=0.8):
    """Πάτημα: ο recorder το βλέπει. Άφημα: η εφαρμογή αντιδρά (π.χ. κλείνει το μενού)."""
    LISTENERS["click"](x, y, button, True)
    el = W.at(x, y)
    el.click_input(button="right" if button == RIGHT else "left")
    time.sleep(gap)


def scenario():
    time.sleep(0.5)
    click(20, 20)                        # Ενέργειες -> ανοίγει μενού
    click(20, 50)                        # Εκτύπωση (μέσα στο μενού, που κλείνει αμέσως)
    click(100, 20, gap=1.2)              # Νέα -> η φόρμα ανοίγει μετά από 0,3 δευτ.
    click(400, 160, gap=0.3)             # πεδίο Πελάτης στη φόρμα
    for ch in "CUST001":
        LISTENERS["press"](KeyCode(ch))
        time.sleep(0.02)
    LISTENERS["press"](K.tab)
    time.sleep(0.3)
    click(330, 360)                      # Αποθήκευση της φόρμας
    click(20, 210, RIGHT)                # δεξί κλικ στη γραμμή -> μενού
    click(60, 230)                       # Διαγραφή
    click(20, 240, gap=0.1)              # διπλό κλικ
    click(20, 240)
    click(160, 20)                       # Αποθήκευση -> ερώτηση
    click(310, 320)                      # Ναι
    for k in (K.ctrl, K.shift, K.f12):
        LISTENERS["press"](k)


R.record("Παραγγελίες")
events = json.load(open("recording.json", encoding="utf-8"))["events"]
draft = open("recording_draft.yaml", encoding="utf-8").read()
print(draft)

import yaml  # noqa: E402
cfg = yaml.safe_load(draft)
steps = [s for s in cfg["steps"]]
expected = [{"click": "Ενέργειες"}, {"click": "Εκτύπωση"},
            {"click": "Νέα", "then": {"window": "Νέα παραγγελία"}},   # the form it opened
            {"fill": {"Πελάτης": "CUST001"}},
            {"click": "Αποθήκευση", "saves": True}, {"right_click": "ITEM-01"}, {"click": "Διαγραφή"},
            {"double_click": "CUST002"}, {"click": "Αποθήκευση", "saves": True}]
res = [(steps == expected, f"βήματα:\n  {steps}\n  αναμενόμενα:\n  {expected}"),
       (cfg.get("answers") == {"Να αποθηκευτεί η παραγγελία;": "Ναι"},
        f"answers: {cfg.get('answers')}"),
       ("in the menu" in draft, "σχόλιο για κλικ μέσα σε μενού"),
       (sum(e["type"] == "popup" for e in events) == 1, "μόνο η ερώτηση καταγράφηκε ως μήνυμα"),
       (sum(e["type"] == "window" for e in events) == 3, "μενού, φόρμα, μενού: ως παράθυρα")]
# ------------------------------------------------ το πρόχειρο ξαναπαίζεται από το ρομπότ
R.PAUSE, R.WAIT_AFTER_CLICK, R.WAIT_AFTER_FIELD, R.SCREENSHOT_ON_MESSAGE = 0, 0.6, 0.2, False
W.popups.clear()
W.clicks.clear()
form.children[1].value = ""
run_dir = R.run("recording_draft.yaml")
import csv  # noqa: E402
rows = list(csv.DictReader(open(os.path.join(run_dir, "results.csv"), encoding="utf-8-sig"), delimiter=";"))
names = [c[0] for c in W.clicks]
res += [(rows and rows[0]["Αποτέλεσμα"] == "OK", f"το πρόχειρο έτρεξε: {rows}"),
        (form.children[1].value == "CUST001", "η τιμή μπήκε στο πεδίο της φόρμας"),
        (names == ["Ενέργειες", "Εκτύπωση", "Νέα", "", "Αποθήκευση", "ITEM-01", "Διαγραφή",
                   "CUST002", "Αποθήκευση", "Ναι"], f"σειρά κλικ στην επανάληψη: {names}")]
for c, m in res:
    print(("PASS " if c else "FAIL ") + m)
sys.exit(0 if all(c for c, _ in res) else 1)
