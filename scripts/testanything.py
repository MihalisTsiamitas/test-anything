"""
testanything.py - Test Anything: ρομπότ (RPA) και εργαλείο δοκιμών για ΟΠΟΙΑΔΗΠΟΤΕ εφαρμογή Windows
(Win32, .NET WinForms/WPF, PowerBuilder, Delphi, VB6, UWP κ.ά.): καταχωρεί τιμές, πατάει κουμπιά και
μενού, διαβάζει τιμές, πιάνει μηνύματα και σφάλματα, ελέγχει ότι η εφαρμογή δέχτηκε ό,τι γράφτηκε, και
κάνει θετικές και αρνητικές δοκιμές (expect, expect_value, expect_error).

Τα βήματα γράφονται σε απλό αρχείο YAML ανά εφαρμογή (χωρίς κώδικα), τα δεδομένα σε CSV ή Excel.

Πώς βρίσκει τα στοιχεία (χωρίς εικόνες):
  1. με το όνομα ή την ετικέτα τους μέσω Windows UI Automation / MSAA (οι περισσότερες εφαρμογές),
     ή με εντοπιστή «type:Button and name:Αποθήκευση», «id:btnSave», «window:Χ > name:Υ»
  2. με πληκτρολόγιο (Tab, συντομεύσεις): δουλεύει σε κάθε εφαρμογή
  3. με θέση μέσα στο παράθυρο [x, y]

Καθολικοί έλεγχοι σε κάθε εφαρμογή, χωρίς εικόνες: ξαναδιαβάζει κάθε τιμή που γράφει, ελέγχει ότι
μπροστά είναι η εφαρμογή και ότι το κουμπί δεν καλύπτεται, διαβάζει μηνύματα και γραμμή κατάστασης,
και περιμένει όσο η εφαρμογή «κολλάει».

Έκτακτη διακοπή όσο τρέχει: Ctrl+Shift+F12 ή το ποντίκι σε γωνία της οθόνης.

Εγκατάσταση (Windows):  pip install -r requirements.txt
ΜΟΝΟ σε test περιβάλλον.

Χρήση:
  python testanything.py inspect "μέρος τίτλου"   -> λίστα στοιχείων του παραθύρου (elements.txt)
  python testanything.py inspect "μέρος τίτλου" --hover -> «δείξε μου»: πλαισιώνει ό,τι δείχνει το ποντίκι
                                                     και γράφει τον εντοπιστή του (hover.txt)
  python testanything.py where   "μέρος τίτλου"   -> θέση ποντικιού μέσα στο παράθυρο, για [x, y]
  python testanything.py popups  "μέρος τίτλου"   -> ανοιχτά μηνύματα και πώς χαρακτηρίζονται
  python testanything.py record  "μέρος τίτλου"   -> καταγράφει κλικ, πληκτρολόγηση και μηνύματα
                                                     μέχρι Ctrl+Shift+F12 (recording.json + πρόχειρο YAML)
  python testanything.py run steps.yaml data.csv  -> εκτέλεση μία φορά ανά εγγραφή (ή data.xlsx)
       --limit 1     μόνο η 1η εγγραφή (δοκιμή)
       --resume      μόνο όσες εγγραφές δεν έχουν ήδη καταχωρηθεί σε προηγούμενη εκτέλεση
       --step        βήμα-βήμα: κόκκινο πλαίσιο και ερώτηση πριν από κάθε ενέργεια
       --sheet ΧΧΧ   φύλλο του Excel (αλλιώς το πρώτο)
     Κάθε εκτέλεση γράφει σε δικό της φάκελο runs/<ημερομηνία_ώρα>_<βήματα>: results.csv, report.html,
     robot_run.log, εικόνες σφαλμάτων/μηνυμάτων, αντίγραφα εισόδων, run_info.json, SHA256SUMS.txt
  python testanything.py check steps.yaml data.csv  -> έλεγχος δεδομένων με τα parameters και σύνοψη,
                                                     χωρίς να αγγίξει την εφαρμογή
       --live        + ψάχνει στην ανοιχτή εφαρμογή τα στοιχεία των βημάτων, χωρίς κλικ
  python testanything.py template steps.yaml [--xlsx] -> άδειο data_template.csv (ή .xlsx) από τα parameters
  python testanything.py selftest                  -> δοκιμές λογικής (προσομοίωση, δεν αγγίζει την οθόνη)
  python testanything.py selftest --windows        -> + δοκιμή σε πραγματικά Windows με τη δοκιμαστική
                                                     εφαρμογή «Robot Test ERP» (~1 λεπτό, μην αγγίζετε τίποτα)

Εγγραφές με πολλές γραμμές (παραγγελίες, τιμολόγια, συνταγές…): στο YAML βάλτε  group_by: "<στήλη>"  και τα βήματα της γραμμής
μέσα σε  for_each_line:. Οι γραμμές του CSV με την ίδια τιμή στη στήλη = μία εγγραφή (π.χ. παραγγελία).
Οι γραμμές καταχωρούνται με πληκτρολόγιο, οπότε η λίστα κυλάει μόνη της (χωρίς scroll bar).
"""
import base64
import csv
import ctypes
import datetime
import getpass
import glob
import hashlib
import html
import json
import logging
import math
import os
import platform
import random
import re
import shutil
import sys
import threading
import time
import unicodedata

try:
    import pyperclip
    import win32api
    import win32gui
    import win32process
    import yaml
    from pywinauto import Application, Desktop, mouse
    from pywinauto import keyboard as _pw_keyboard
    from pywinauto.keyboard import send_keys as _pw_send_keys
except ImportError as _e:                      # φιλικό μήνυμα αντί για traceback
    _missing = getattr(_e, "name", None) or str(_e)
    sys.exit(f"ΔΕΝ ΕΤΡΕΞΕ: λείπει η βιβλιοθήκη «{_missing}». Τρέξτε μία φορά:\n"
             f"  py -m pip install -r \"{os.path.join(os.path.dirname(os.path.abspath(__file__)), 'requirements.txt')}\"\n"
             "(Το Test Anything τρέχει σε Windows.)")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import uia_fast  # noqa: E402  (γρήγορη ανάγνωση στοιχείων: μία ερώτηση UIA ανά παράθυρο)

# Συντομεύσεις με γράμμα (^v, ^s, %f) στέλνονται με τον κωδικό του πλήκτρου (virtual key). Το
# pywinauto ψάχνει το γράμμα στην ενεργή διάταξη πληκτρολογίου· σε μη λατινική (π.χ. ελληνική) δεν
# το βρίσκει και το Ctrl+V της επικόλλησης δεν φτάνει ποτέ στην εφαρμογή.
_LETTER_VKS = {f"VK_{c}": ord(c) for c in "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"}
if isinstance(getattr(_pw_keyboard, "CODES", None), dict):
    _pw_keyboard.CODES.update(_LETTER_VKS)
_MOD_LETTER = re.compile(r"([\^%+]+)([A-Za-z0-9])")


def _layout_safe(keys):
    """«^v» -> «^{VK_V}», «%f» -> «%{VK_F}»: ίδιο αποτέλεσμα σε κάθε διάταξη πληκτρολογίου.
    Πλήκτρα σε άγκιστρα ({TAB}, +{TAB}, ^{END}) και κείμενο χωρίς Ctrl/Alt/Shift μένουν ως έχουν."""
    return _MOD_LETTER.sub(lambda m: f"{m.group(1)}{{VK_{m.group(2).upper()}}}", str(keys))


def send_keys(keys, *args, **kw):
    """Το send_keys του pywinauto, με τις συντομεύσεις ανεξάρτητες από τη διάταξη πληκτρολογίου."""
    return _pw_send_keys(_layout_safe(keys), *args, **kw)

for _stream in (sys.stdout, sys.stderr):       # ελληνικά σωστά και όταν η έξοδος πάει σε αρχείο
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

# ============================================================================ ΡΥΘΜΙΣΕΙΣ
PAUSE = 0.2                 # αναμονή μετά από κάθε ενέργεια (αυξήστε αν η εφαρμογή είναι αργή)
WAIT_AFTER_FIELD = 0.3      # πόσο περιμένει για μήνυμα μετά από κάθε πεδίο (δευτ.)
WAIT_AFTER_CLICK = 3        # πόσο περιμένει για μήνυμα μετά από κλικ/πλήκτρα
FIND_TIMEOUT = 5            # πόσο ψάχνει ένα στοιχείο πριν αποτύχει
SCREENSHOT_ON_MESSAGE = True  # εικόνα κάθε μηνύματος ΜΟΝΟ ως τεκμήριο (η ανάγνωση γίνεται από κείμενο)
VERIFY_VALUES = True        # ξαναδιαβάζει κάθε τιμή που γράφει και τη συγκρίνει με την αναμενόμενη
STATUS_BAR_ERRORS = True    # σφάλμα στη γραμμή κατάστασης = ΣΦΑΛΜΑ εγγραφής
HANG_TIMEOUT = 60           # δευτ. που περιμένει μια εφαρμογή που δεν αποκρίνεται, πριν σταματήσει
RETRIES = 1                 # αποτυχία ΠΡΙΝ από το βήμα αποθήκευσης (saves: true): ξαναδοκιμάζει την εγγραφή
EMERGENCY_STOP = True       # Ctrl+Shift+F12 ή ποντίκι σε γωνία της οθόνης = άμεση διακοπή
SCREENSHOT_ON_ERROR = True  # εικόνα του παραθύρου σε κάθε σφάλμα, ΜΟΝΟ ως τεκμήριο
NOTIFY = True               # ειδοποίηση των Windows στο τέλος της εκτέλεσης
OPTIONAL_TIMEOUT = 3        # πόσο περιμένει ένα προαιρετικό βήμα (optional: true) πριν το παραλείψει
SMART_WAIT = True           # μετά από κλικ: συνεχίζει νωρίτερα ΜΟΝΟ αν τα Windows δείχνουν ότι η εφαρμογή
                            # τελείωσε (περιμένει τον χρήστη, χωρίς κλεψύδρα)· αλλιώς πλήρης αναμονή
QUIET_TIME = 0.8            # δευτ. συνεχούς ησυχίας που χρειάζονται για να συνεχίσει νωρίτερα
START_CHECK = True          # πριν από την εκτέλεση: η εφαρμογή πρέπει να είναι στην αρχική οθόνη (χωρίς
                            # ανοιχτές φόρμες/μηνύματα, π.χ. φόρμα που έμεινε μετά από έκτακτη διακοπή)
HUMAN_PACE = 0.5            # παύση πριν από κάθε ενέργεια, σαν άνθρωπος (±30%)· 0 = όσο πιο γρήγορα γίνεται
VERSION = "2026-12-06"

# Λέξεις σφάλματος (πεζά, χωρίς τόνους, σ αντί για ς). Αλλάζουν και από το YAML (error_words).
ERROR_WORDS = (r"σφαλμα|λαθοσ|αποτυχ|δεν επιτρεπ|δεν βρεθ|δεν μπορ|δεν υπαρχ|μη εγκυρ|"
               r"δεν αποθηκευ|δεν καταχωρ|δεν ολοκληρ|υποχρεωτικ|error|fail|invalid|"
               r"not allowed|sqlstate|validation|exception")
# Κρίσιμα σφάλματα: σταματά όλη η εκτέλεση
FATAL_WORDS = r"execution error|application error|null object|system error|unhandled|has stopped"
FIELD_TYPES = {"Edit", "ComboBox", "Document", "Spinner", "DataItem"}
IGNORE_CLASSES = {"tooltips_class32", "IME", "MSCTFIME UI"}
# Νέο παράθυρο με τέτοια στοιχεία είναι παράθυρο εργασίας (φόρμα, αναζήτηση, λίστα επιλογής) και
# ΟΧΙ μήνυμα: μένει ανοιχτό και τα επόμενα βήματα δουλεύουν μέσα του.
WORK_TYPES = {"ComboBox", "List", "Table", "DataGrid", "DataItem", "Tree", "Tab", "Spinner",
              "Slider", "Calendar"}
MENU_TYPES = {"Menu", "List", "Tree", "ToolTip"}       # αναδυόμενο μενού / λίστα που ανοίγει
MENU_CLASSES = {"#32768", "ComboLBox"}                 # μενού και λίστα combo των Windows
WORK_CLASSES = ("pbdw", "combobox", "listbox", "syslistview32", "systreeview32", "systabcontrol32")
ES_READONLY = 0x0800
WS_CAPTION = 0x00C00000                                # γραμμή τίτλου: τα αναδυόμενα μενού δεν έχουν

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                    handlers=[logging.StreamHandler()])     # + runs/<…>/robot_run.log σε κάθε εκτέλεση
log = logging.getLogger("robot")


class AppError(Exception):
    """Σφάλμα ή άγνωστη ερώτηση από την εφαρμογή: η εγγραφή σημειώνεται ως αποτυχημένη."""


class FatalAppError(AppError):
    """Κρίσιμο σφάλμα ή η εφαρμογή έκλεισε: σταματά όλη η εκτέλεση."""


class StopRequested(Exception):
    """Έκτακτη διακοπή από τον χρήστη: το ρομπότ σταματά αμέσως, χωρίς άλλα κλικ ή καθαρισμό."""


class _SkipStep(Exception):
    """Βήμα-βήμα: ο χρήστης επέλεξε να παραλειφθεί το βήμα."""


# ============================================================================ Διακοπή, φάκελος εκτέλεσης
OUT_DIR = "."               # φάκελος της τρέχουσας εκτέλεσης (runs/...): εικόνες, log, αποτελέσματα
STEP_MODE = False           # run --step: ερώτηση πριν από κάθε ενέργεια
STOP = threading.Event()    # έκτακτη διακοπή (από Ctrl+Shift+F12, γωνία οθόνης ή βήμα-βήμα)
STOP_KEYS = "Ctrl+Shift+F12"
_stop_reason = [""]
NOTES = []                  # σημειώσεις της εκτέλεσης (π.χ. αυτόματη απενεργοποίηση έξυπνης αναμονής)


def _out(name):
    return os.path.join(OUT_DIR, name)


def _stop_text():
    return f"Διακοπή από τον χρήστη ({_stop_reason[0] or STOP_KEYS})"


def _request_stop(reason):
    _stop_reason[0] = reason
    STOP.set()


def _check_stop():
    if STOP.is_set():
        raise StopRequested(_stop_text())


def _pace():
    """Μικρή παύση πριν από κάθε ενέργεια, με φυσική διακύμανση (σαν άνθρωπος): δίνει χρόνο στις
    αργές εφαρμογές να «προλάβουν» και να μη χάσουν κλικ ή πλήκτρα."""
    if HUMAN_PACE and HUMAN_PACE > 0:
        _sleep(HUMAN_PACE * random.uniform(0.7, 1.3))


def _sleep(t):
    """Αναμονή που κόβεται αμέσως με την έκτακτη διακοπή."""
    if STOP.is_set() or (t > 0 and STOP.wait(t)):
        raise StopRequested(_stop_text())


class _StopWatch(threading.Thread):
    """Όσο τρέχει το ρομπότ: Ctrl+Shift+F12 ή ποντίκι σε γωνία της κύριας οθόνης = διακοπή
    (όπως το fail-safe του PyAutoGUI). Η γωνία «οπλίζει» αφού το ποντίκι βγει μία φορά από γωνία,
    ώστε να μη σταματήσει αν ήταν ήδη εκεί στην αρχή."""
    VK = (0x11, 0x10, 0x7B)                    # Ctrl, Shift, F12

    def __init__(self, corners=True):
        super().__init__(daemon=True)
        self.corners, self.halt = corners, threading.Event()

    def run(self):
        try:
            w, h = win32api.GetSystemMetrics(0), win32api.GetSystemMetrics(1)
        except Exception:
            w = h = 0
        armed = False
        while not self.halt.wait(0.05):
            try:
                if all(win32api.GetAsyncKeyState(vk) & 0x8000 for vk in self.VK):
                    return _request_stop(STOP_KEYS)
            except Exception:
                pass
            if not (self.corners and w and h):
                continue
            try:
                x, y = win32api.GetCursorPos()
            except Exception:                  # π.χ. κλειδωμένη οθόνη
                continue
            corner = x in (0, w - 1) and y in (0, h - 1)
            if corner and armed:
                return _request_stop("ποντίκι σε γωνία της οθόνης")
            armed = armed or not corner


def _highlight(el=None, rect=None, owner=None):
    """Κόκκινο πλαίσιο γύρω από στοιχείο (ή περιοχή) της οθόνης, για «βήμα-βήμα» και «δείξε μου».
    Ζωγραφίζεται πάνω στην οθόνη και σβήνει μόλις ξαναζωγραφιστεί το παράθυρο."""
    try:
        if el is not None:
            el.draw_outline(colour="red", thickness=3)
        elif rect is not None and owner is not None:
            from pywinauto.win32structures import RECT
            owner.draw_outline(colour="red", thickness=3, rect=RECT(*rect))
    except Exception:
        pass


def _ask_step(what, near=None):
    """Βήμα-βήμα: ρωτά τον χρήστη «εκτέλεση / παράλειψη / διακοπή». Από κονσόλα με το πληκτρολόγιο·
    αλλιώς (π.χ. όταν το τρέχει το Claude Code) με μικρό παράθυρο πάνω από όλα, μακριά από το στοιχείο."""
    if sys.stdin is not None and sys.stdin.isatty():
        ans = _norm(input(f"\n[βήμα-βήμα] {what}\n   Enter = εκτέλεση, π = παράλειψη, δ = διακοπή: "))
        ans = ans.strip()
        return "stop" if ans in ("δ", "d", "q") else "skip" if ans in ("π", "p", "s") else "run"
    try:
        import tkinter as tk
        choice = ["stop"]
        root = tk.Tk()
        root.title("Test Anything: βήμα-βήμα")
        root.attributes("-topmost", True)
        tk.Label(root, text=what, justify="left", wraplength=440, padx=14, pady=12).pack()
        bar = tk.Frame(root)
        bar.pack(pady=(0, 12))

        def pick(c):
            choice[0] = c
            root.destroy()
        for text, c in (("Εκτέλεση (Enter)", "run"), ("Παράλειψη", "skip"), ("Διακοπή (Esc)", "stop")):
            tk.Button(bar, text=text, width=15, command=lambda c=c: pick(c)).pack(side="left", padx=4)
        root.bind("<Return>", lambda e: pick("run"))
        root.bind("<Escape>", lambda e: pick("stop"))
        root.protocol("WM_DELETE_WINDOW", lambda: pick("stop"))
        root.update_idletasks()
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        w, h = root.winfo_width(), root.winfo_height()
        x = 20 if near and (near[0] + near[2]) / 2 > sw / 2 else sw - w - 20
        root.geometry(f"+{x}+{max(0, sh - h - 90)}")
        root.focus_force()
        root.mainloop()
        return choice[0]
    except Exception:
        r = win32api.MessageBox(0, f"{what}\n\nΝαι = εκτέλεση, Όχι = παράλειψη, Άκυρο = διακοπή",
                                "Test Anything: βήμα-βήμα", 0x3 | 0x40000)   # YESNOCANCEL, TOPMOST
        return {6: "run", 7: "skip"}.get(r, "stop")


def _notify(title, text, seconds=6):
    """Ειδοποίηση των Windows (μπαλόνι/toast) στο τέλος, μόνο με pywin32 (χωρίς PowerShell).
    Χωρίς ήχο: ο χρήστης θέλει γραπτή ειδοποίηση, όχι μπιπ."""
    try:
        import win32con
        wc = win32gui.WNDCLASS()
        wc.hInstance = win32api.GetModuleHandle(None)
        wc.lpszClassName = "TestAnythingNotify"
        wc.lpfnWndProc = {win32con.WM_DESTROY: lambda *a: 0}
        try:
            win32gui.RegisterClass(wc)
        except Exception:
            pass                                # ήδη καταχωρημένη
        hwnd = win32gui.CreateWindow(wc.lpszClassName, "Test Anything", win32con.WS_OVERLAPPED, 0, 0,
                                     0, 0, 0, 0, wc.hInstance, None)
        icon = win32gui.LoadIcon(0, win32con.IDI_INFORMATION)
        flags = win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP | win32gui.NIF_INFO
        win32gui.Shell_NotifyIcon(win32gui.NIM_ADD, (hwnd, 0, flags, win32con.WM_USER + 20, icon,
                                                     "Test Anything", text[:255], 200, title[:63]))
        for _ in range(int(seconds * 10)):
            win32gui.PumpWaitingMessages()
            time.sleep(0.1)
        win32gui.Shell_NotifyIcon(win32gui.NIM_DELETE, (hwnd, 0))
        win32gui.DestroyWindow(hwnd)
    except Exception as e:
        log.info("Η ειδοποίηση των Windows δεν εμφανίστηκε (%s)", e)


# ============================================================================ Βοηθητικά
def _norm(s):
    """Πεζά, χωρίς τόνους, ς -> σ: για σύγκριση κειμένων."""
    s = unicodedata.normalize("NFD", s or "")
    return "".join(c for c in s if not unicodedata.combining(c)).lower().replace("ς", "σ")


def _norm_label(s):
    """Όπως _norm, χωρίς & (υπογράμμιση γράμματος), : στο τέλος και διπλά κενά."""
    return " ".join(_norm((s or "").replace("&", "")).strip().rstrip(":").split())


def _name(e):
    s = uia_fast.snap_of(e)                    # όνομα της μαζικής ανάγνωσης (λίγα δευτ.)
    return s.name if s is not None else (e.element_info.name or "")


def _ctype(e):
    return getattr(e.element_info, "control_type", None) or ""


def _aid(e):
    s = uia_fast.snap_of(e)
    return s.aid if s is not None else (getattr(e.element_info, "automation_id", None) or "")


def _first(els):
    """Το πρώτο στοιχείο σε σειρά ανάγνωσης (πάνω-αριστερά), προτιμώντας τα ενεργά."""
    def key(e):
        r = e.rectangle()
        try:
            enabled = e.is_enabled()
        except Exception:
            enabled = True
        return (not enabled, r.top, r.left)
    return sorted(els, key=key)[0]


def _enabled(e):
    try:
        return bool(e.is_enabled())
    except Exception:
        return True


def _readonly(e):
    """Πεδίο μόνο για ανάγνωση (π.χ. το κείμενο «Λεπτομέρειες» ενός μηνύματος σφάλματος)."""
    try:
        return bool(e.iface_value.CurrentIsReadOnly)
    except Exception:
        return False


def _nearest_field(label_rect, fields, max_gap=400):
    """Το πεδίο δίπλα σε μια ετικέτα: πρώτα δεξιά στην ίδια γραμμή, αλλιώς από κάτω."""
    lr = label_rect
    cy = (lr.top + lr.bottom) / 2
    rects = [(f, f.rectangle()) for f in fields]
    right = [(r.left - lr.right, f) for f, r in rects
             if r.top <= cy <= r.bottom and r.left >= lr.right - 5]
    right = [x for x in right if x[0] <= max_gap]
    if right:
        return min(right, key=lambda x: x[0])[1]
    below = [(r.top - lr.bottom, f) for f, r in rects
             if r.top >= lr.bottom - 5 and r.left < lr.right and r.right > lr.left]
    below = [x for x in below if x[0] <= max_gap]
    if below:
        return min(below, key=lambda x: x[0])[1]
    return None


def _esc_keys(v):
    """Τιμή μέσα σε 'keys': τα ειδικά σύμβολα (+ ^ % ~ ( ) { }) γράφονται ως κείμενο."""
    return re.sub(r"([+^%~(){}\[\]])", r"{\1}", str(v))


def _subst(arg, row, keys=False):
    """Αντικαθιστά ${στήλη} με την τιμή της στήλης από το CSV (δέχεται ελληνικά ονόματα στηλών)."""
    if isinstance(arg, dict):
        return {k: _subst(v, row, keys) for k, v in arg.items()}
    if isinstance(arg, list):
        return [_subst(v, row, keys) for v in arg]
    if not isinstance(arg, str):
        return arg

    def rep(m):
        col = m.group(1).strip()
        if col not in row:
            raise AppError(f"Η στήλη «{col}» δεν υπάρχει στο CSV")
        return _esc_keys(row[col]) if keys else str(row[col])
    return re.sub(r"\$\{([^}]+)\}", rep, arg)


def _is_nav(keys):
    """Μόνο πλήκτρα μετακίνησης (Tab, βελάκια, Home/End); Τότε αρκεί σύντομη αναμονή για μήνυμα."""
    return re.sub(r"\{(TAB|DOWN|UP|LEFT|RIGHT|HOME|END)(\s+\d+)?\}|\+", "", keys, flags=re.I) == ""


def _text_of(e):
    """Όνομα και (αν υπάρχει) τιμή ενός στοιχείου."""
    s = uia_fast.snap_of(e)
    t = _name(e)
    if s is not None and s.has_value is False:   # η μαζική ανάγνωση: δεν έχει τιμή
        return t
    try:
        v = e.iface_value.CurrentValue
        if v:
            t = f"{t} {v}"
    except Exception:
        pass
    return t


def _pid_of(hwnd):
    try:
        return win32process.GetWindowThreadProcessId(hwnd)[1]
    except Exception:
        return None


def _is_hung(hwnd):
    """Η εφαρμογή δεν αποκρίνεται (Windows: «Δεν αποκρίνεται»);"""
    try:
        return bool(ctypes.windll.user32.IsHungAppWindow(hwnd))
    except Exception:
        return False


def _is_password(e):
    try:
        return bool(e.element_info.element.CurrentIsPassword)
    except Exception:
        return False


def _has_focus(e):
    """True/False αν το στοιχείο έχει το focus, None αν η εφαρμογή δεν το λέει."""
    try:
        return bool(e.has_keyboard_focus())
    except Exception:
        pass
    try:
        return bool(e.element_info.element.CurrentHasKeyboardFocus)
    except Exception:
        return None


def _read_value(e):
    """Η τιμή που δείχνει ένα πεδίο, χωρίς εικόνα. Δοκιμάζει με τη σειρά UI Automation (Value),
    MSAA (LegacyIAccessible, π.χ. παλιό PowerBuilder), Win32 (WM_GETTEXT) και κείμενο εγγράφου.
    Επιστρέφει την πρώτη μη κενή τιμή, "" αν το πεδίο είναι κενό, None αν δεν διαβάζεται."""
    readers = (
        lambda: e.iface_value.CurrentValue,
        lambda: e.legacy_properties().get("Value"),
        lambda: _win32_text(e),
        lambda: e.iface_text.DocumentRange.GetText(-1),
    )
    got = None
    for read in readers:
        try:
            v = read()
        except Exception:
            continue
        if v is None:
            continue
        v = str(v)
        if v.strip():
            return v
        got = ""
    return got


def _win32_text(e):
    h = getattr(e.element_info, "handle", None)
    if not h:
        return None
    from pywinauto.controls.hwndwrapper import HwndWrapper
    return HwndWrapper(h).window_text()


def _nums(s):
    """Πιθανές αριθμητικές τιμές ενός κειμένου: «1.234,50» -> {1234.5}, «1.234» -> {1.234, 1234},
    «3,5» -> {3.5}. Κενό σύνολο αν δεν είναι αριθμός."""
    t = re.sub(r"[\s€$%]", "", str(s or ""))
    if not re.fullmatch(r"[-+]?[\d.,]*\d[\d.,]*", t):
        return set()
    out = set()
    for dec, th in ((",", "."), (".", ",")):
        whole, _, frac = t.partition(dec)
        if th in frac:
            continue
        if th in whole:
            groups = whole.lstrip("+-").split(th)
            if not groups[0] or any(len(g) != 3 for g in groups[1:]):
                continue
            whole = whole.replace(th, "")
        try:
            out.add(round(float(whole + ("." + frac if dec in t else "")), 9))
        except ValueError:
            pass
    return out


def _as_date(s):
    for fmt in DATE_INPUTS + ("%d/%m/%Y %H:%M", "%d/%m/%Y %H:%M:%S"):
        try:
            return datetime.datetime.strptime(str(s).strip(), fmt).date()
        except ValueError:
            pass
    return None


def _same_value(expected, actual):
    """Ίδια τιμή; Αγνοεί κεφαλαία, τόνους και κενά, δέχεται άλλη μορφή αριθμού (3,5 = 3.50) ή
    ημερομηνίας (5/12/26 = 05/12/2026), και τιμή που η εφαρμογή συμπλήρωσε με περιγραφή
    (CUST001 = «CUST001 - Φαρμακείο Χ»). Κενή αναμενόμενη τιμή δεν ελέγχεται."""
    e, a = _norm_label(expected), _norm_label(actual)
    if not e or e == a:
        return True
    ne, na = _nums(expected), _nums(actual)
    if ne and na:
        return bool(ne & na)
    de, da = _as_date(expected), _as_date(actual)
    if de and da:
        return de == da
    return re.search(r"(?<!\w)" + re.escape(e) + r"(?!\w)", a) is not None


def paste(text):
    """Γράφει κείμενο μέσω clipboard: ασφαλές για ελληνικά, κόμματα, σύμβολα."""
    _check_stop()
    pyperclip.copy(str(text))
    send_keys("^v")
    _sleep(PAUSE)


# ============================================================================ Εντοπιστές
LOC_KEYS = ("name", "id", "type", "class", "index", "window")
_LOC_START = re.compile(r"^\s*(?:name|id|type|class|index|window):")
_LOC_AND = re.compile(r"\s+and\s+(?=[A-Za-z_]+:)")     # «and» πριν από κλειδί (και λάθος κλειδί)
_LOC_IN = re.compile(r"\s+>\s+")


def _split_unquoted(s, rx):
    """Χωρίζει το s όπου ταιριάζει το rx, όχι όμως μέσα σε '...' ή "..." (π.χ. name:'Α > Β')."""
    out, start, pos, quote = [], 0, 0, None
    while pos < len(s):
        ch = s[pos]
        if quote:
            if ch == quote:
                quote = None
        elif ch in "'\"" and (pos == 0 or s[pos - 1] in ": "):
            quote = ch
        else:
            m = rx.match(s, pos)
            if m and m.end() > pos:
                out.append(s[start:pos])
                start = pos = m.end()
                continue
        pos += 1
    out.append(s[start:])
    return out
CLICKABLE = {"Button", "MenuItem", "ListItem", "TabItem", "CheckBox", "RadioButton", "Hyperlink",
             "TreeItem", "SplitButton", "DataItem"}


def _parse_locator(s):
    """Εντοπιστής (όπως στο Robocorp RPA.Windows): «type:Button and name:Αποθήκευση», «id:btnSave»,
    «window:Νέα παραγγελία and name:OK», «name:Γραμμές > type:Edit and index:2» (> = μέσα σε).
    Επιστρέφει [{κλειδί: τιμή}, ...] ή None όταν το κείμενο είναι απλό όνομα/ετικέτα."""
    if not isinstance(s, str) or not _LOC_START.match(s):
        return None
    parts = []
    for n, chunk in enumerate(_split_unquoted(s.strip(), _LOC_IN)):
        d = {}
        for term in _split_unquoted(chunk.strip(), _LOC_AND):
            m = re.fullmatch(r"(name|id|type|class|index|window):(.*)", term.strip(), re.S)
            if not m:
                raise ValueError(f"Μη έγκυρος εντοπιστής «{s}»: δεν καταλαβαίνω το «{term.strip()}»")
            key, val = m.group(1), m.group(2).strip()
            if len(val) >= 2 and val[0] == val[-1] and val[0] in "'\"":
                val = val[1:-1]
            if key in d:
                raise ValueError(f"Μη έγκυρος εντοπιστής «{s}»: το {key}: δίνεται δύο φορές")
            if key == "index":
                if not val.isdigit() or int(val) < 1:
                    raise ValueError(f"Μη έγκυρος εντοπιστής «{s}»: το index: θέλει αριθμό 1, 2, 3…")
                val = int(val)
            if key == "window" and n > 0:
                raise ValueError(f"Μη έγκυρος εντοπιστής «{s}»: το window: μπαίνει μόνο στην αρχή")
            d[key] = val
        parts.append(d)
    return parts


def _obj(objects, x):
    """«@όνομα» -> ό,τι έχει η αποθήκη στοιχείων (objects) για αυτό το όνομα."""
    if isinstance(x, str) and x.startswith("@"):
        key = _norm_label(x[1:])
        for k, v in (objects or {}).items():
            if _norm_label(k) == key:
                return v
        raise ValueError(f"Το «{x}» δεν υπάρχει στην αποθήκη στοιχείων (objects)")
    return x


def _cls(e):
    try:
        c = getattr(e.element_info, "class_name", None)
        return c if c is not None else e.class_name()
    except Exception:
        return ""


def _match_part(e, crit, contains=False):
    if "type" in crit and _norm(_ctype(e)) != _norm(crit["type"]):
        return False
    if "id" in crit and _aid(e) != crit["id"]:
        return False
    if "class" in crit and _norm(_cls(e)) != _norm(crit["class"]):
        return False
    if "name" in crit:
        n, t = _norm_label(_name(e)), _norm_label(crit["name"])
        if not (n == t or (contains and t and t in n)):
            return False
    return True


def _rect_key(e):
    try:
        r = e.rectangle()
        return (r.left, r.top, r.right, r.bottom)
    except Exception:
        return None


def _reading_order(els):
    return sorted(els, key=lambda e: (e.rectangle().top, e.rectangle().left))


def _same_el(a, b):
    """Το ίδιο στοιχείο της οθόνης;"""
    if a is None or b is None:
        return False
    if a is b:
        return True
    try:
        if a.element_info == b.element_info:
            return True
    except Exception:
        pass
    return (_ctype(a), _name(a), _rect_key(a)) == (_ctype(b), _name(b), _rect_key(b))


def _label_of(field, group):
    """Η ετικέτα (Text) δίπλα σε ένα πεδίο: αυτή που θα έβρισκε το fill."""
    fields = [e for e in group if _ctype(e) in FIELD_TYPES]
    best = None
    for t in group:
        if _ctype(t) != "Text" or not _name(t).strip():
            continue
        f = _nearest_field(t.rectangle(), fields)
        if f is not None and _same_el(f, field):
            r, fr = t.rectangle(), field.rectangle()
            d = abs(fr.left - r.right) + abs(fr.top - r.top)
            if best is None or d < best[0]:
                best = (d, _name(t).strip().rstrip(":").strip())
    return best[1] if best else ""


class _Lazy:
    """Λίστα που υπολογίζεται μόνο όσο χρειάζεται και ξαναδιαβάζεται χωρίς νέο κόστος."""
    def __init__(self, it):
        self._it, self._done = iter(it), []

    def __iter__(self):
        i = 0
        while True:
            if i < len(self._done):
                yield self._done[i]
            else:
                try:
                    item = next(self._it)
                except StopIteration:
                    return
                self._done.append(item)
                yield item
            i += 1


_WAIT_CURSORS = []


def _cursor_busy():
    """Ο δείκτης του ποντικιού είναι κλεψύδρα (η εφαρμογή επεξεργάζεται, π.χ. αποθηκεύει);"""
    try:
        if not _WAIT_CURSORS:
            _WAIT_CURSORS.extend([win32gui.LoadCursor(0, 32514), win32gui.LoadCursor(0, 32650)])
        return win32gui.GetCursorInfo()[1] in _WAIT_CURSORS
    except Exception:
        return False


# ============================================================================ Ρομπότ
class Robot:
    def __init__(self, title, answers=None, error_words=None, start=None, no_verify=None, objects=None,
                 cleanup_answers=None):
        self.title = title
        self.cleanup_answers = list((cleanup_answers or {}).items())
        self.objects = dict(objects or {})
        self.step_timeout, self.saved, self.cur_line, self.last_step = None, None, "", ""
        self.full_wait, self.pending_until, self._sb_ready, self._hproc = False, 0.0, False, None
        self.cut_window = None      # (από, έως): αναμονή που η έξυπνη αναμονή έκοψε νωρίτερα
        self.shots, self.step_log = [], []
        self.no_verify = {_norm_label(x) for x in (no_verify or [])}
        self.captured, self.checks, self.unreadable = {}, [0, 0], []
        self.status_bars, self.status_last = [], ""
        self.title_re = f".*{re.escape(title)}.*"
        self.answers = list((answers or {}).items())
        self.error_re = error_words or ERROR_WORDS
        self.start = start
        self.closing = False        # εκτελείται βήμα closes_app: το κλείσιμο της εφαρμογής είναι αναμενόμενο
        self.closed = False         # η εφαρμογή έκλεισε από βήμα closes_app (ξανανοίγει για την επόμενη εγγραφή)
        self._connect()
        self.baseline = set()
        self.recent = []            # μηνύματα της τρέχουσας εγγραφής (για expect)
        self._refresh_main()

    def _connect(self):
        """Συνδέεται στο ανοιχτό παράθυρο της εφαρμογής· αν δεν υπάρχει, την ανοίγει με το start:."""
        try:
            self.app = Application(backend="uia").connect(title_re=self.title_re, found_index=0,
                                                          timeout=3)
        except Exception:
            if not self.start:
                raise LookupError(f"Δεν βρέθηκε ανοιχτό παράθυρο με τίτλο «{self.title}»")
            Application(backend="uia").start(self.start)
            self.app = Application(backend="uia").connect(title_re=self.title_re, found_index=0,
                                                          timeout=60)
        self.win = self.app.window(title_re=self.title_re, found_index=0)

    def reopen(self):
        """Μετά από βήμα closes_app: ξανανοίγει την εφαρμογή (start:) για την επόμενη εγγραφή."""
        if not self.start:
            raise FatalAppError("Η εφαρμογή έκλεισε στο τέλος της προηγούμενης εγγραφής (closes_app) "
                                "και δεν υπάρχει start: στο YAML για να ξανανοίξει")
        self._connect()
        self._refresh_main()
        self._hproc, self.closed = None, False
        log.info("Η εφαρμογή ξανάνοιξε για την επόμενη εγγραφή (start: %s)", self.start)

    # ---------------------------------------------------------------- παράθυρο & στοιχεία
    def _refresh_main(self):
        self.w = self.win.wrapper_object()
        self.main_handle = self.w.handle
        self.pid = self.w.process_id()

    def windows(self):
        """Τα ορατά παράθυρα της εφαρμογής: πρώτα όσα άνοιξαν πάνω από το κύριο (φόρμες, μενού,
        λίστες επιλογής, από το πιο πρόσφατο), τελευταίο το κύριο."""
        out = []
        for hw in self._top_windows():
            try:
                out.append(Desktop(backend="uia").window(handle=hw.handle).wrapper_object())
            except Exception:
                pass
        return out + [self.w]

    def iter_windows_and_elements(self, title=None):
        """(παράθυρο, [ορατά στοιχεία]) ένα-ένα, από το πιο πρόσφατο: τα στοιχεία ενός παραθύρου
        διαβάζονται μόνο όταν φτάσει η σειρά του, ώστε η αναζήτηση να σταματά νωρίς (ταχύτητα)."""
        wt = _norm_label(title) if title else None
        for w in self.windows():
            if wt is not None and wt not in _norm_label(_name(w)):
                continue
            els = uia_fast.visible_descendants(w)    # μία ερώτηση UIA για όλο το παράθυρο
            if els is not None:
                yield w, els
                continue
            els = []                                 # όχι UIA: ένα-ένα, όπως πάντα
            try:
                for e in w.descendants():
                    try:
                        if e.is_visible():
                            els.append(e)
                    except Exception:
                        pass
            except Exception:
                pass
            yield w, els

    def windows_and_elements(self):
        """[(παράθυρο, [ορατά στοιχεία]), ...] με τη σειρά του windows()."""
        return list(self.iter_windows_and_elements())

    def _lazy(self, title=None):
        return _Lazy(self.iter_windows_and_elements(title))

    def elements_by_window(self):
        """[[ορατά στοιχεία παραθύρου], ...] με τη σειρά του windows()."""
        return [els for _, els in self.windows_and_elements()]

    def elements(self):
        """Όλα τα ορατά στοιχεία της εφαρμογής (UI Automation), σε όλα τα παράθυρά της."""
        return [e for g in self.elements_by_window() for e in g]

    def _window_of(self, el):
        """(παράθυρο, στοιχεία του) που περιέχει το στοιχείο."""
        for w, g in self.windows_and_elements():
            if any(_same_el(x, el) for x in g):
                return w, g
        return None, []

    def _t(self, timeout):
        """Πόσο ψάχνει: όσο λέει το βήμα (timeout/optional), αλλιώς FIND_TIMEOUT."""
        if timeout is not None:
            return timeout
        return self.step_timeout if self.step_timeout is not None else FIND_TIMEOUT

    def _obj(self, x):
        return _obj(self.objects, x)

    def _resolve(self, parts, types=None):
        """Εντοπιστής -> (στοιχείο που επιλέγεται ή None, όλα όσα ταιριάζουν στο τελευταίο μέρος).
        Ψάχνει πρώτα στο πιο πρόσφατο παράθυρο· με window: μόνο σε παράθυρα με αυτόν τον τίτλο."""
        pairs = self._lazy(parts[0].get("window"))
        if len(parts) == 1 and set(parts[0]) == {"window"}:   # σκέτο window: το ίδιο το παράθυρο
            wins = [w for w, _ in pairs]
            return (wins[0] if wins else None), wins
        scopes, chosen, hits = _Lazy(g for _, g in pairs), None, []
        for i, d in enumerate(parts):
            crit = {k: v for k, v in d.items() if k not in ("window", "index")}
            if i == 0 and not crit and "index" not in d:      # μόνο window: απλώς περιορίζει
                continue
            last = i == len(parts) - 1
            tf = types if (last and "type" not in d) else None
            hits = []
            for contains in ((False, True) if "name" in crit else (False,)):
                for g in scopes:
                    hits = [e for e in g if (tf is None or _ctype(e) in tf) and _match_part(e, crit, contains)]
                    if hits:
                        break
                if hits:
                    break
            if not hits:
                return None, []
            if "index" in d:
                ordered = _reading_order(hits)
                if d["index"] > len(ordered):
                    return None, []
                chosen = ordered[d["index"] - 1]
                hits = [chosen]
            else:
                chosen = _first(hits)
            if not last:
                try:
                    scopes = [[k for k in chosen.descendants() if k.is_visible()]]
                except Exception:
                    scopes = [[]]
        return chosen, hits

    def _candidates(self, name, types=None):
        """Όλα τα στοιχεία που ταιριάζουν σε όνομα ή εντοπιστή, στο παράθυρο όπου θα ψάξει πρώτα."""
        parts = _parse_locator(name)
        if parts:
            return self._resolve(parts, types)[1]
        target = _norm_label(name)
        groups = _Lazy(g for _, g in self.iter_windows_and_elements())
        for match in (lambda e: _norm_label(_name(e)) == target or _aid(e) == name,
                      lambda e: bool(target) and target in _norm_label(_name(e))):
            for group in groups:
                hits = [e for e in group if (types is None or _ctype(e) in types) and match(e)]
                if hits:
                    return hits
        return []

    def _locate(self, name, types=None):
        """Το στοιχείο που θα χρησιμοποιηθεί για ένα όνομα/εντοπιστή (χωρίς αναμονή)."""
        parts = _parse_locator(name)
        if parts:
            return self._resolve(parts, types)[0]
        hits = self._candidates(name, types)
        return _first(hits) if hits else None

    def find(self, name, types=None, timeout=None):
        """Στοιχείο με όνομα, automation id ή εντοπιστή («type:Button and name:Αποθήκευση»):
        πρώτα ακριβές ταίριασμα, μετά 'περιέχει'. Ψάχνει πρώτα στο πιο πρόσφατο παράθυρο (μενού/φόρμα
        που μόλις άνοιξε). Αν το στοιχείο εμφανίζεται ή ενεργοποιείται μόνο αφού πατηθεί κάτι άλλο,
        περιμένει έως timeout."""
        end = time.time() + self._t(timeout)
        while True:
            found = self._locate(name, types)
            if found is not None and _enabled(found):
                return found
            if time.time() >= end:
                if found is not None:
                    raise LookupError(f"Το «{name}» υπάρχει αλλά είναι ανενεργό (γκρίζο): "
                                      "μάλλον πρέπει πρώτα να γίνει κάποιο άλλο βήμα"
                                      + self._blocked_hint())
                raise LookupError(f"Δεν βρέθηκε στοιχείο «{name}»" + self._blocked_hint())
            _sleep(0.25)

    def _blocked_hint(self):
        """Αν το κύριο παράθυρο είναι κλειδωμένο (άλλο παράθυρο της εφαρμογής περιμένει απάντηση,
        π.χ. φόρμα ή διάλογος που έμεινε ανοιχτός): ποιο, για να φαίνεται στο σφάλμα. Αλλιώς ""."""
        try:
            if win32gui.IsWindowEnabled(self.main_handle):
                return ""
            titles = [_name(w) for w in self.windows() if w is not self.w]
        except Exception:
            return ""
        who = f" «{titles[0]}»" if titles and titles[0] else ""
        return (f" — το κύριο παράθυρο είναι κλειδωμένο από άλλο παράθυρο{who}, που πρέπει "
                "πρώτα να κλείσει ή να απαντηθεί")

    def _field_candidates(self, label):
        """Τα πεδία καταχώρησης για μια ετικέτα ή εντοπιστή, στο παράθυρο όπου θα ψάξει πρώτα."""
        parts = _parse_locator(label)
        if parts:
            out = []
            for el in self._resolve(parts)[1]:
                if _ctype(el) == "Text":                     # ετικέτα: το πεδίο δίπλα της
                    grp = self._window_of(el)[1]
                    el = _nearest_field(el.rectangle(), [e for e in grp if _ctype(e) in FIELD_TYPES])
                if el is not None:
                    out.append(el)
            return out
        target = _norm_label(label)
        for _, els in self.iter_windows_and_elements():
            fields = [e for e in els if _ctype(e) in FIELD_TYPES]
            out = [e for e in fields if _norm_label(_name(e)) == target or _aid(e) == label]
            for lab in (e for e in els if _ctype(e) == "Text" and _norm_label(_name(e)) == target):
                f = _nearest_field(lab.rectangle(), fields)
                if f is not None and not any(f is x for x in out):
                    out.append(f)
            if out:
                return out
        return []

    def _locate_field(self, label):
        """Το πεδίο που θα συμπληρωθεί για μια ετικέτα ή εντοπιστή (χωρίς αναμονή)."""
        parts = _parse_locator(label)
        if parts:
            el = self._resolve(parts)[0]
            if el is not None and _ctype(el) == "Text":
                grp = self._window_of(el)[1]
                el = _nearest_field(el.rectangle(), [e for e in grp if _ctype(e) in FIELD_TYPES])
            return el
        c = self._field_candidates(label)
        return c[0] if c else None

    def find_field(self, label, timeout=None):
        """Πεδίο καταχώρησης: με όνομα/automation id, από την ετικέτα που έχει δίπλα του, ή με
        εντοπιστή. Ψάχνει πρώτα στο πιο πρόσφατο παράθυρο και περιμένει το πεδίο να ενεργοποιηθεί."""
        end = time.time() + self._t(timeout)
        while True:
            found = self._locate_field(label)
            if found is not None and _enabled(found):
                return found
            if time.time() >= end:
                if found is not None:
                    raise LookupError(f"Το πεδίο «{label}» υπάρχει αλλά είναι ανενεργό (γκρίζο)")
                raise LookupError(f"Δεν βρέθηκε πεδίο «{label}»")
            _sleep(0.25)

    def _confirm(self, what, el=None, point=None):
        """Βήμα-βήμα (run --step): κόκκινο πλαίσιο εκεί που θα γίνει η ενέργεια και ερώτηση."""
        if not STEP_MODE:
            return
        near = None
        if el is not None:
            _highlight(el)
            near = _rect_key(el)
        elif point is not None:
            near = (point[0] - 12, point[1] - 12, point[0] + 12, point[1] + 12)
            _highlight(rect=near, owner=self.w)
        ans = _ask_step(what, near)
        if ans == "stop":
            raise StopRequested("Διακοπή από τον χρήστη (βήμα-βήμα)")
        if ans == "skip":
            raise _SkipStep()

    # ---------------------------------------------------------------- ενέργειες
    def click(self, target, button="left", double=False):
        """Κλικ: όνομα στοιχείου (κουμπί, μενού, καρτέλα...) ή θέση [x, y] στο παράθυρο.
        button="right" για δεξί κλικ, double=True για διπλό κλικ."""
        kind = "Δεξί κλικ" if button == "right" else "Διπλό κλικ" if double else "Κλικ"
        if isinstance(target, (list, tuple)):
            x, y = int(target[0]), int(target[1])
            r = self.w.rectangle()
            self._confirm(f"{kind} στη θέση [{x}, {y}]", point=(r.left + x, r.top + y))
            self._clear_view(r.left + x, r.top + y, f"[{x}, {y}]")
            _check_stop()
            self.w.click_input(button=button, coords=(x, y), double=double)
        elif str(target).lower().endswith(".png"):
            raise ValueError("Το κλικ με εικόνα (.png) δεν υποστηρίζεται: χρησιμοποιήστε όνομα, "
                             "εντοπιστή, πληκτρολόγιο ή θέση [x, y]")
        else:
            el = self.find(str(target))
            self._confirm(f"{kind} στο «{target}»", el=el)
            self._click_el(el, str(target), button, double)
        _sleep(PAUSE)

    def _click_el(self, e, what, button="left", double=False):
        r = e.rectangle()
        self._clear_view((r.left + r.right) // 2, (r.top + r.bottom) // 2, what)
        _check_stop()
        e.click_input(button=button, double=double)

    def _ours_at(self, x, y):
        """Στο σημείο (x, y) της οθόνης φαίνεται η εφαρμογή (και όχι άλλο παράθυρο από πάνω);"""
        try:
            return _pid_of(win32gui.GetAncestor(win32gui.WindowFromPoint((x, y)), 2)) == self.pid
        except Exception:
            return True

    def _clear_view(self, x, y, what):
        """Πριν από κλικ: αν άλλο παράθυρο καλύπτει το σημείο, φέρνει μπροστά την εφαρμογή·
        αν συνεχίζει να καλύπτεται, σταματά αντί να πατήσει σε ξένο παράθυρο."""
        if self._ours_at(x, y):
            return
        try:
            self.ensure_front(what)
        except AppError:
            pass
        if not self._ours_at(x, y):
            try:
                other = win32gui.GetWindowText(win32gui.GetAncestor(win32gui.WindowFromPoint((x, y)), 2))
            except Exception:
                other = ""
            raise AppError(f"Το «{what}» καλύπτεται από άλλο παράθυρο"
                           f"{' («' + other + '»)' if other else ''}: δεν πάτησα")

    def ensure_front(self, what):
        """Πριν από πληκτρολόγηση/κλικ: μπροστά πρέπει να είναι η εφαρμογή (ή παράθυρό της).
        Αν δεν είναι, τη φέρνει μία φορά· αν πάλι δεν είναι, σταματά για να μη γράψει αλλού."""
        try:
            if _pid_of(win32gui.GetForegroundWindow()) == self.pid:
                return
        except Exception:
            return
        log.warning("[%s] Μπροστά ήταν άλλο παράθυρο: φέρνω την εφαρμογή μπροστά", what)
        try:
            self.win.set_focus()
        except Exception:
            pass
        _sleep(PAUSE + 0.2)
        if _pid_of(win32gui.GetForegroundWindow()) != self.pid:
            raise AppError(f"[{what}] Μπροστά είναι άλλο παράθυρο, όχι η εφαρμογή: σταμάτησα "
                           "για να μη γράψω σε λάθος σημείο")

    def wait_responsive(self, what):
        """Όσο η εφαρμογή «δεν αποκρίνεται» (π.χ. αποθηκεύει), περιμένει έως HANG_TIMEOUT."""
        end = time.time() + HANG_TIMEOUT
        while _is_hung(self.main_handle):
            if time.time() >= end:
                raise FatalAppError(f"[{what}] Η εφαρμογή δεν αποκρίνεται εδώ και {HANG_TIMEOUT} δευτ.")
            _sleep(0.5)

    def verify(self, e, label, expected, how):
        """Ξαναδιαβάζει την τιμή ενός πεδίου (χωρίς εικόνα) και τη συγκρίνει με την αναμενόμενη.
        True: ίδια, None: δεν διαβάζεται/δεν ελέγχεται, AppError: διαφορετική."""
        if (not VERIFY_VALUES or _norm_label(label) in self.no_verify or str(expected) == ""
                or _is_password(e)):
            return None
        actual = _read_value(e)
        if actual is None:
            return None
        if not _same_value(expected, actual):
            raise AppError(f"Πεδίο «{label}»: {how} «{actual.strip()}» αντί για «{expected}». "
                           "Αν η εφαρμογή απλώς το δείχνει αλλιώς, βάλτε το πεδίο στο no_verify")
        return True

    def _count(self, label, *results):
        if any(r is True for r in results):
            self.checks[0] += 1
        elif VERIFY_VALUES and _norm_label(label) not in self.no_verify:
            self.checks[1] += 1
            self.unreadable.append(label)

    def _check_focus(self, field, label):
        """Μετά το κλικ σε πεδίο: αν φανερά το focus πήγε σε ΑΛΛΟ πεδίο, ξανακλικ ή σφάλμα."""
        for attempt in (1, 2):
            if _has_focus(field) is not False:
                return
            try:
                fe, _ = _focused()
            except Exception:
                return
            if _ctype(fe) not in FIELD_TYPES:
                return
            a, b = fe.rectangle(), field.rectangle()
            if a.left < b.right and b.left < a.right and a.top < b.bottom and b.top < a.bottom:
                return                       # το focus είναι πάνω στο πεδίο (π.χ. κελί πίνακα)
            if attempt == 1:
                self._click_el(field, label)
                _sleep(PAUSE)
        raise AppError(f"Το πεδίο «{label}» δεν πήρε το focus: δεν έγραψα")

    def fill(self, fields):
        """Καταχωρεί {ετικέτα: τιμή}: βρίσκει το πεδίο, αντικαθιστά την τιμή, πατά Tab
        (ώστε να γίνει ο έλεγχος της εφαρμογής) και ελέγχει για μήνυμα."""
        for label, value in fields.items():
            _pace()
            field = self.find_field(label)
            try:
                self._confirm(f"Συμπλήρωση «{label}» = «{'***' if _is_password(field) else value}»",
                              el=field)
            except _SkipStep:
                log.info("[βήμα-βήμα] παράλειψη πεδίου «%s»", label)
                continue
            self._click_el(field, label)
            _sleep(PAUSE)
            self._check_focus(field, label)
            self.ensure_front(f"πεδίο «{label}»")
            send_keys("{END}+{HOME}")   # επιλογή υπάρχουσας τιμής ώστε να αντικατασταθεί
            paste(value)
            before = self.verify(field, label, value, "γράφτηκε")
            _check_stop()
            send_keys("{TAB}")
            _sleep(PAUSE)
            self.check_messages(f"πεδίο «{label}»")
            self._count(label, before, self.verify(field, label, value, "μετά το Tab έχει"))

    def wait_for(self, name, timeout=None):
        """Περιμένει να ανοίξει παράθυρο με αυτόν τον τίτλο ή να εμφανιστεί και να ενεργοποιηθεί
        στοιχείο με αυτό το όνομα/εντοπιστή (π.χ. φόρμα που αργεί να ανοίξει). Έως 30 δευτ.
        ή όσο λέει το timeout του βήματος."""
        if timeout is None:
            timeout = self.step_timeout if self.step_timeout is not None else 30
        target = _norm_label(name)
        end = time.time() + timeout
        while True:
            if target and any(target in _norm_label(_name(w)) for w in self.windows()):
                return None
            try:
                self.find(name, timeout=0)
                return None
            except LookupError:
                if time.time() >= end:
                    raise LookupError(f"Δεν εμφανίστηκε «{name}» μέσα σε {timeout} δευτ.")
            _sleep(0.5)

    def _text_seen(self, text, since=0):
        """Φαίνεται τώρα το κείμενο στα παράθυρα, στη γραμμή κατάστασης ή σε μήνυμα της εγγραφής;
        since: μόνο μηνύματα από αυτή τη θέση του self.recent (then: όσα βγήκαν μετά το βήμα)."""
        target = _norm(text)
        hay = [_norm(f"{t} {b}") for _, t, b in self.recent[since:]]
        hay += [_norm(_name(w)) for w in self.windows()] + [_norm(self._status_text())]
        hay += [_norm(_text_of(e)) for e in self.elements()]
        return any(target in h for h in hay)

    def expect(self, text, timeout=None):
        """Επιβεβαιώνει ότι ένα κείμενο φαίνεται στο παράθυρο ή εμφανίστηκε σε μήνυμα."""
        end = time.time() + self._t(timeout)
        while True:
            if self._text_seen(text):
                return
            if time.time() >= end:
                raise AppError(f"Δεν εμφανίστηκε το κείμενο «{text}»")
            _sleep(0.5)

    def _window_open(self, title, main=True, main_before=None):
        """Είναι ανοιχτό παράθυρο με αυτόν τον τίτλο; Και φόρμα-παράθυρο μέσα στο κύριο (MDI).
        main=False: ο τίτλος του κύριου παραθύρου δεν μετρά (για «έκλεισε η φόρμα»).
        main_before: ο τίτλος του κύριου ΠΡΙΝ από το βήμα· τότε το κύριο μετρά μόνο αν ο τίτλος του
        ΑΛΛΑΞΕ σε αυτόν (π.χ. Explorer -> «Downloads»), όχι αν τον είχε ήδη («ERP - Πελάτες»)."""
        target = _norm_label(title)
        for w in self.windows():
            if w is self.w and (not main or (main_before is not None
                                             and target in _norm_label(main_before))):
                continue
            if target and target in _norm_label(_name(w)):
                return True
        return self._locate(title, types=WINDOW_TYPES) is not None

    def _then_before(self):
        """Ό,τι χρειάζεται το then από την κατάσταση ΠΡΙΝ από το βήμα."""
        try:
            title = _name(self.w)
        except Exception:
            title = None
        return {"title": title, "recent": len(self.recent)}

    def _then_fails(self, kind, v, before=None):
        """Ένας έλεγχος του then: "" αν ισχύει τώρα, αλλιώς τι βρέθηκε αντί γι' αυτό. Ό,τι δεν
        διαβάστηκε (παράθυρο που άλλαζε εκείνη τη στιγμή) ΔΕΝ μετρά ως «έκλεισε / χάθηκε»."""
        before = before or {}
        try:
            if kind == "window":
                return "" if self._window_open(v, main_before=before.get("title")) \
                    else f"δεν άνοιξε το παράθυρο «{v}»"
            if kind == "closed":
                return f"δεν έκλεισε το παράθυρο «{v}»" if self._window_open(v, main=False) else ""
            if kind == "shows":
                return "" if self._text_seen(v, since=before.get("recent", 0)) \
                    else f"δεν φαίνεται το κείμενο «{v}»"
            if kind == "gone":
                return f"φαίνεται ακόμα το «{v}»" if self._locate(v) is not None else ""
            if kind == "enabled":
                el = self._locate(v)
                if el is None:
                    return f"δεν βρέθηκε το «{v}»"
                return "" if _enabled(el) else f"το «{v}» είναι ανενεργό (γκρίζο)"
            label, exp = v
            got = self.read_label(label, timeout=0).strip()
            if (exp == "" and got) or not _same_value(exp, got):
                return f"«{label}» δείχνει «{got}» αντί για «{exp}»"
            return ""
        except LookupError as e:
            return str(e)
        except (AppError, StopRequested):
            raise
        except Exception as e:
            return f"δεν διαβάστηκε η οθόνη για «{_then_text(kind, v)}» ({type(e).__name__})"

    def check_then(self, then, row, desc, before=None):
        """Έλεγχος αποτελέσματος του βήματος (then:): ό,τι πρέπει να ισχύει ΜΕΤΑ το βήμα, όπως το
        είπε ο χρήστης ή όπως φάνηκε στην καταγραφή (άνοιξε / έκλεισε παράθυρο, κείμενο, τιμή,
        ενεργό κουμπί). Ξανακοιτάζει κάθε THEN_POLL δευτ. έως THEN_TIMEOUT (ή then: timeout) και
        στο μεταξύ χειρίζεται μηνύματα όπως πάντα. Δεν ξαναπατά ποτέ το βήμα (όχι διπλή
        καταχώρηση): αν δεν ισχύσει, ΣΦΑΛΜΑ με ό,τι βρήκε. «Χάθηκε / έκλεισε» μετρά μόνο αν λείπει
        σε ABSENT_POLLS συνεχόμενους ελέγχους και η εφαρμογή αποκρίνεται (όχι από οθόνη που δεν
        διαβάστηκε). before: από _then_before(). Επιστρέφει τι επιβεβαιώθηκε."""
        then = _then_for_row(then, row)
        if then is None:                 # κενή στήλη του CSV: αυτή η εγγραφή δεν έχει έλεγχο
            return None
        try:
            then = _then_resolve(then, self._obj)          # @όνομα της αποθήκης στοιχείων
            conds = _then_conditions(then)
            limit = _then_timeout(then)
        except (TypeError, ValueError) as e:              # τιμή από το CSV που δεν ταιριάζει
            raise AppError(f"then: {e}") from None
        limit = THEN_TIMEOUT if limit is None else limit
        end, absent = time.time() + limit, {}
        while True:
            fails, waiting = [], False
            for k, v in conds:
                f = self._then_fails(k, v, before)
                if k in ("gone", "closed"):
                    if not f and _is_hung(self.main_handle):
                        f = f"η εφαρμογή δεν αποκρίνεται: δεν επιβεβαιώθηκε «{_then_text(k, v)}»"
                    absent[(k, v)] = 0 if f else absent.get((k, v), 0) + 1
                    if not f and absent[(k, v)] < ABSENT_POLLS:
                        f, waiting = f"δεν επιβεβαιώθηκε ακόμα «{_then_text(k, v)}»", True
                if f:
                    fails.append(f)
            if not fails:
                self.check_messages(f"μετά το «{desc}»", wait=0, smart=False)   # μήνυμα μαζί
                text = "; ".join(_then_text(k, v) for k, v in conds)
                log.info("[%s] επιβεβαιώθηκε: %s", desc, text)
                return text
            confirming = waiting and all(f.startswith("δεν επιβεβαιώθηκε ακόμα") for f in fails)
            if time.time() >= end and not confirming:
                raise AppError(f"Μετά το βήμα: {'; '.join(fails)} (περίμενα {limit:g} δευτ.)")
            _sleep(THEN_POLL)
            self.check_messages(f"μετά το «{desc}»", wait=0, smart=False)

    def screenshot(self, name="screen"):
        fn = f"{name}_{datetime.datetime.now():%Y%m%d_%H%M%S}.png"
        self.w.capture_as_image().save(_out(fn))
        self.shots.append(fn)

    def error_shot(self, rec_no):
        """Τη στιγμή του σφάλματος: τα στοιχεία της οθόνης σε κείμενο (error_…_elements.txt, για
        διάγνωση χωρίς εικόνα) και, αν SCREENSHOT_ON_ERROR, εικόνα του πιο πρόσφατου παραθύρου
        ΜΟΝΟ ως τεκμήριο (ο αυτοματισμός δεν τη διαβάζει)."""
        stamp = f"error_{rec_no:03d}_{datetime.datetime.now():%H%M%S_%f}"
        self._dump_elements(f"{stamp}_elements.txt")
        if not SCREENSHOT_ON_ERROR:
            return
        fn = f"{stamp}.png"
        try:
            wins = self.windows()
        except Exception:
            wins = [self.w]
        for w in wins:
            try:
                w.capture_as_image().save(_out(fn))
                self.shots.append(fn)
                return
            except Exception:
                continue

    def _dump_elements(self, fn):
        """Γράφει στον φάκελο της εκτέλεσης τα παράθυρα και τα στοιχεία τους (όπως το inspect)."""
        try:
            text = "\n".join(_elements_lines(self))
        except Exception as e:                    # η εφαρμογή έκλεισε ή άλλαζε εκείνη τη στιγμή
            text = f"(δεν διαβάστηκαν τα στοιχεία της οθόνης: {e})"
        try:
            with open(_out(fn), "w", encoding="utf-8") as f:
                f.write(text + "\n")
            log.info("Στοιχεία της οθόνης τη στιγμή του σφάλματος: %s", fn)
        except OSError as e:
            log.warning("Δεν γράφτηκε το %s: %s", fn, e)

    def _log_step(self, desc, t0, outcome):
        self.step_log.append((datetime.datetime.now().strftime("%H:%M:%S"), self.cur_line, desc,
                              round(time.time() - t0, 2), outcome))

    def do(self, step, row, lines=None):
        """Εκτελεί ένα βήμα του YAML, π.χ. {"click": "Αποθήκευση"} ή
        {"click": "Αποθήκευση", "saves": True}. lines: οι γραμμές της εγγραφής (για for_each_line).
        Επιλογές βήματος: optional (παράλειψη αν δεν εμφανιστεί), timeout (δευτ.), saves (εδώ
        αποθηκεύεται η εγγραφή: πριν από αυτό επιτρέπεται επανάληψη, μετά ποτέ), expect_error
        (αρνητική δοκιμή: το βήμα ΠΡΕΠΕΙ να βγάλει μήνυμα σφάλματος με αυτό το κείμενο· κενό =
        κανονικό βήμα, ώστε μία στήλη να δίνει και θετικές και αρνητικές περιπτώσεις), then
        (έλεγχος αποτελέσματος: τι πρέπει να ισχύει ΜΕΤΑ το βήμα, βλ. check_then)."""
        action, arg, opts = _split_step(step)
        if action == "for_each_line":
            return self.for_each_line(arg, row, lines or [row])
        _check_stop()
        desc = _describe(step)
        if self.last_step:                         # μήνυμα που άργησε να βγει από το προηγούμενο βήμα
            # Πριν από το βήμα αποθήκευσης: ολοκληρώνεται κάθε αναμονή που η έξυπνη αναμονή έκοψε
            # νωρίτερα, ώστε να μην πατηθεί «Αποθήκευση» πάνω σε μήνυμα σφάλματος που αργεί.
            rest = self.pending_until - time.time() if opts.get("saves") else 0.0
            self.check_messages(f"μετά το «{self.last_step}»", wait=max(0.0, rest), smart=False)
            if opts.get("saves"):
                self.pending_until = 0.0
        self.last_step = desc
        self.wait_responsive(desc)
        optional = bool(opts.get("optional"))
        if opts.get("timeout") is not None:
            self.step_timeout = float(opts["timeout"])
        elif optional:
            self.step_timeout = float(OPTIONAL_TIMEOUT)
        want_err = str(_subst(opts.get("expect_error") or "", row)).strip()
        saved_before = self.saved
        # βήμα αποθήκευσης ή αναμενόμενου σφάλματος: πάντα πλήρης αναμονή για μήνυμα
        self.full_wait = bool(opts.get("saves") or want_err)
        if opts.get("saves") and self.saved is not None:
            self.saved = True                      # από εδώ και πέρα η εγγραφή μπορεί να αποθηκεύτηκε
        if action in ("click", "right_click", "double_click", "type", "keys", "menu", "scroll",
                      "scroll_to"):
            _pace()
        t0, proved = time.time(), None
        try:
            if want_err:
                return self._do_expect_error(action, arg, row, desc, want_err, t0)
            if opts.get("closes_app"):
                out = self._do_close(action, arg, row)
            else:
                before = self._then_before() if opts.get("then") is not None else None
                out = self._do(action, arg, row)
                if before is not None:                 # έλεγχος αποτελέσματος του βήματος
                    proved = self.check_then(opts["then"], row, desc, before)
        except _SkipStep:
            self.saved = saved_before
            self._log_step(desc, t0, "παραλείφθηκε (βήμα-βήμα)")
            return None
        except LookupError as e:
            self.saved = saved_before              # δεν βρέθηκε: δεν πατήθηκε τίποτα
            if optional:
                log.info("[%s] προαιρετικό βήμα: δεν εμφανίστηκε, συνεχίζω", desc)
                self._log_step(desc, t0, "προαιρετικό: δεν εμφανίστηκε, παραλείφθηκε")
                return None
            self._log_step(desc, t0, f"ΣΦΑΛΜΑ: {e}")
            raise
        except StopRequested:
            self._log_step(desc, t0, "ΔΙΑΚΟΠΗ")
            raise
        except Exception as e:
            self._log_step(desc, t0, f"ΣΦΑΛΜΑ: {e}")
            raise
        finally:
            self.step_timeout, self.full_wait = None, False
        self._log_step(desc, t0, f"OK · επιβεβαιώθηκε: {proved}" if proved else "OK")
        return out

    def _do_close(self, action, arg, row):
        """Βήμα closes_app: η ενέργεια κλείνει την εφαρμογή (π.χ. κλικ «Close», Alt+F4). Μηνύματα
        που βγαίνουν στο κλείσιμο χειρίζονται όπως πάντα· μετά περιμένει να τερματιστεί η εφαρμογή
        (έως HANG_TIMEOUT). Αν μείνει ανοιχτή: AppError. Αν έκλεισε: closed, και η επόμενη εγγραφή
        την ξανανοίγει με το start:."""
        self.closing = True
        try:
            out = self._do(action, arg, row)
            end = time.time() + HANG_TIMEOUT
            while self.app.is_process_running():
                if time.time() >= end:
                    raise AppError(f"Η εφαρμογή δεν έκλεισε μέσα σε {HANG_TIMEOUT} δευτ. μετά το βήμα "
                                   "που την κλείνει (closes_app)")
                self.check_messages("κλείσιμο εφαρμογής", wait=0.5, smart=False)
            self.closed = True
            log.info("Η εφαρμογή έκλεισε, όπως ορίζει το βήμα (closes_app)")
            return out
        finally:
            self.closing = False

    def _do_expect_error(self, action, arg, row, desc, want, t0):
        """Αρνητική δοκιμή: εκτελεί το βήμα και περιμένει μήνυμα σφάλματος που περιέχει το «want».
        Αν βγει: το μήνυμα έχει ήδη κλείσει, το βήμα είναι OK. Αν δεν βγει ή βγει άλλο: AppError."""
        try:
            self._do(action, arg, row)
            wait = self.step_timeout if self.step_timeout is not None else WAIT_AFTER_CLICK
            self.check_messages(desc, wait=wait, smart=False)   # σφάλμα που αργεί λίγο
        except FatalAppError:
            raise
        except AppError as e:
            if _norm(want) in _norm(str(e)):
                log.info("[%s] αναμενόμενο σφάλμα: %s", desc, e)
                self._log_step(desc, t0, f"OK: βγήκε το αναμενόμενο σφάλμα «{want}»")
                return None
            raise AppError(f"Περίμενα σφάλμα «{want}», βγήκε άλλο: {e}") from e
        raise AppError(f"Περίμενα μήνυμα σφάλματος «{want}», αλλά δεν εμφανίστηκε")

    def _do(self, action, arg, row):
        m = re.fullmatch(r"\$\{([^}]+)\}", arg.strip()) if isinstance(arg, str) else None
        arg = _subst(arg, row, keys=(action == "keys"))
        if action in ("click", "right_click", "double_click", "wait_for"):
            arg = self._obj(arg)
        elif action in ("fill", "expect_value", "scroll_to"):
            arg = {self._obj(k): v for k, v in arg.items()}
        elif action == "capture":
            arg = {c: self._obj(v) for c, v in arg.items()}
        if action in ("type", "keys", "menu", "scroll") and STEP_MODE:
            el = None
            if action in ("type", "keys"):
                try:
                    el = _focused()[0]
                except Exception:
                    el = None
            what = {"type": "Πληκτρολόγηση στο πεδίο με το focus", "keys": f"Πλήκτρα {arg}",
                    "menu": f"Μενού {arg}", "scroll": f"Κύλιση {arg}"}[action]
            self._confirm(what, el=el)
        smart = not self.full_wait
        if action in ("click", "right_click", "double_click"):
            self.click(arg, button="right" if action == "right_click" else "left",
                       double=(action == "double_click"))
            return self.check_messages(f"{action.replace('_', ' ')} {arg!r}", WAIT_AFTER_CLICK,
                                       smart=smart)
        if action == "fill":
            return self.fill(arg)
        if action == "type":
            self.ensure_front("πληκτρολόγηση")
            paste(arg)
            self._verify_focused(arg, m.group(1).strip() if m else None)
            return self.check_messages("πληκτρολόγηση", WAIT_AFTER_FIELD)
        if action == "keys":
            self.ensure_front(f"πλήκτρα {arg!r}")
            _check_stop()
            send_keys(str(arg), pause=0.05, with_spaces=True)
            _sleep(PAUSE)
            wait = WAIT_AFTER_FIELD if _is_nav(str(arg)) else WAIT_AFTER_CLICK
            return self.check_messages(f"πλήκτρα {arg!r}", wait, smart=smart)
        if action == "menu":
            _check_stop()
            self.w.menu_select(str(arg))
            _sleep(PAUSE)
            return self.check_messages(f"μενού {arg!r}", WAIT_AFTER_CLICK, smart=smart)
        if action == "wait":
            _sleep(float(arg))
            return None
        if action == "wait_for":
            return self.wait_for(str(arg))
        if action == "expect":
            return self.expect(str(arg))
        if action == "capture":         # {στήλη στο results.csv: ετικέτα στην οθόνη}
            return self.capture(arg)
        if action == "expect_value":    # {ετικέτα στην οθόνη: αναμενόμενη τιμή}
            for label, exp in arg.items():
                v = self.read_label(str(label)).strip()
                if (str(exp) == "" and v) or not _same_value(str(exp), v):
                    raise AppError(f"«{label}» δείχνει «{v}» αντί για «{exp}»")
            return None
        if action == "screenshot":
            return self.screenshot(str(arg))
        if action == "scroll":          # [x, y, βήματα]: ροδέλα ποντικιού στη θέση (αρνητικά = κάτω)
            x, y, n = (int(v) for v in arg)
            r = self.w.rectangle()
            _check_stop()
            mouse.scroll(coords=(r.left + x, r.top + y), wheel_dist=n)
            _sleep(PAUSE)
            return None
        if action == "scroll_to":       # {εντοπιστής: κάθετη θέση %} ή {εντοπιστής: [οριζόντια, κάθετη]}
            return self.scroll_to(arg)
        raise ValueError(f"Άγνωστη ενέργεια «{action}»")

    def scroll_to(self, targets):
        """Κυλά λίστα / πίνακα / έγγραφο ΑΚΡΙΒΩΣ στη θέση (%) που καταγράφηκε, με το ScrollPattern
        των Windows (όχι με τη ροδέλα: ίδια θέση σε κάθε μέγεθος παραθύρου). Ξαναδιαβάζει τη θέση·
        αν δεν έφτασε εκεί (± SCROLL_TOLERANCE μονάδες): ΣΦΑΛΜΑ."""
        for loc, val in targets.items():
            try:
                h, v = _scroll_pair(val)
            except ValueError as e:              # τιμή από το CSV που δεν είναι ποσοστό
                raise AppError(f"scroll_to «{loc}»: {e}") from None
            el = _scrollable(self.find(loc))
            if el is None:
                raise AppError(f"Το «{loc}» δεν κυλάει τώρα (δεν έχει μπάρα κύλισης)")
            sp = el.iface_scroll
            for want, ok, what in ((h, sp.CurrentHorizontallyScrollable, "οριζόντια"),
                                   (v, sp.CurrentVerticallyScrollable, "κάθετα")):
                if want is not None and not ok:
                    raise AppError(f"Το «{loc}» δεν κυλάει {what} τώρα")
            self._confirm(f"Κύλιση «{loc}» στο {_pct_text(h, v)}", el=el)
            _check_stop()
            try:
                sp.SetScrollPercent(SCROLL_NO_CHANGE if h is None else h,
                                    SCROLL_NO_CHANGE if v is None else v)
            except Exception as e:                # π.χ. COM E_INVALIDARG από την εφαρμογή
                raise AppError(f"Η κύλιση του «{loc}» απέτυχε: {e}") from None
            got = self._scroll_settled(sp, h, v)
            for want, have, what in ((h, got[0], "οριζόντια"), (v, got[1], "κάθετη")):
                if want is not None and abs(have - want) > SCROLL_TOLERANCE:
                    raise AppError(f"«{loc}»: η {what} θέση έμεινε {have:.1f}% αντί για {want:g}%")
            log.info("[scroll_to %s] θέση: %s", loc, _pct_text(*(round(g, 1) if g >= 0 else None
                                                                 for g in got)))
        return None

    @staticmethod
    def _scroll_settled(sp, h, v):
        """Ξαναδιαβάζει τη θέση έως SCROLL_SETTLE_TIMEOUT, μέχρι να φτάσει εκεί που ζητήθηκε."""
        end = time.time() + SCROLL_SETTLE_TIMEOUT
        while True:
            _sleep(max(PAUSE, 0.1))
            got = (float(sp.CurrentHorizontalScrollPercent), float(sp.CurrentVerticalScrollPercent))
            if all(w is None or abs(g - w) <= SCROLL_TOLERANCE for w, g in zip((h, v), got)) \
                    or time.time() >= end:
                return got

    def _verify_focused(self, value, label=None):
        """Μετά από type: ξαναδιαβάζει το πεδίο που έχει το focus (αν είναι πεδίο κειμένου)."""
        if not VERIFY_VALUES or str(value) == "":
            return
        try:
            fe, pwd = _focused()
        except Exception:
            return
        if pwd or _ctype(fe) not in ("Edit", "ComboBox", "Document"):
            return
        label = label or _name(fe) or "πεδίο με το focus"
        self._count(label, self.verify(fe, label, value, "γράφτηκε"))

    def read_label(self, label, timeout=None):
        """Η τιμή που δείχνει η οθόνη για μια ετικέτα: πεδίο με αυτό το όνομα, ή το πεδίο/κείμενο
        δεξιά ή κάτω από την ετικέτα. Διαβάζει και γκρίζα (μόνο για ανάγνωση) πεδία."""
        target, parts = _norm_label(label), _parse_locator(label)
        end = time.time() + self._t(timeout)
        while True:
            if parts:                    # εντοπιστής: δείχνει κατευθείαν το πεδίο ή το κείμενο-τιμή
                el = self._resolve(parts)[0]
                if el is not None:
                    v = _read_value(el) if _ctype(el) in FIELD_TYPES else _name(el)
                    if v is not None:
                        return v
            for _, els in ([] if parts else self.iter_windows_and_elements()):
                for f in (x for x in els if _ctype(x) in FIELD_TYPES
                          and (_norm_label(_name(x)) == target or _aid(x) == label)):
                    v = _read_value(f)
                    if v is not None:
                        return v
                for lab in (x for x in els if _ctype(x) == "Text" and _norm_label(_name(x)) == target):
                    # Και κενά κείμενα: αν η τιμή δίπλα στην ετικέτα είναι ακόμα κενή (π.χ. ο αριθμός
                    # παραγγελίας λίγο μετά την αποθήκευση), επιστρέφεται "" ώστε το capture να
                    # περιμένει, αντί να διαβαστεί λάθος η επόμενη ετικέτα.
                    cands = [x for x in els if x is not lab and (_ctype(x) in FIELD_TYPES or _ctype(x) == "Text")]
                    f = _nearest_field(lab.rectangle(), cands)
                    if f is not None:
                        v = _read_value(f) if _ctype(f) in FIELD_TYPES else _name(f)
                        if v is not None:
                            return v
            if time.time() >= end:
                raise LookupError(f"Δεν βρέθηκε τιμή για «{label}» στην οθόνη")
            _sleep(0.25)

    def capture(self, fields):
        """Κρατά τιμές που δείχνει η εφαρμογή (π.χ. τον αριθμό παραγγελίας) για το results.csv."""
        for col, label in fields.items():
            end = time.time() + self._t(None)
            while True:
                v = self.read_label(str(label)).strip()
                if v or time.time() >= end:
                    break
                _sleep(0.25)
            if not v:
                raise AppError(f"Η τιμή «{label}» είναι κενή στην οθόνη")
            self.captured[str(col)] = v
            log.info("Κράτησα %s = %s", col, v)

    def for_each_line(self, steps, row, lines):
        """Εκτελεί τα βήματα μία φορά για κάθε γραμμή της εγγραφής. Οι γραμμές μπαίνουν με
        πληκτρολόγιο (Tab/Enter/βελάκι), οπότε η λίστα κυλάει μόνη της όσες γραμμές κι αν είναι.
        Το ${#} δίνει τον αριθμό της γραμμής (1, 2, 3, ...)."""
        try:
            for idx, line in enumerate(lines, start=1):
                values = {**row, **line, "#": str(idx)}
                self.cur_line = str(idx)
                for step in steps:
                    try:
                        self.do(step, values)
                    except LookupError as e:
                        raise LookupError(f"Γραμμή {idx}: {e}") from e
                    except AppError as e:
                        raise type(e)(f"Γραμμή {idx}: {e}") from e
        finally:
            self.cur_line = ""

    # ---------------------------------------------------------------- μηνύματα / σφάλματα
    def _top_windows(self):
        return [w for w in Desktop(backend="win32").windows(process=self.pid, visible_only=True)
                if w.handle != self.main_handle and w.class_name() not in IGNORE_CLASSES]

    def reset_baseline(self):
        """Στην αρχή κάθε εγγραφής: ό,τι παράθυρο είναι ήδη ανοιχτό δεν θεωρείται μήνυμα."""
        old = self.main_handle
        self._refresh_main()
        self.baseline = {w.handle for w in self._top_windows()}
        self.recent, self.last_step, self.pending_until = [], "", 0.0
        self.captured, self.checks, self.unreadable = {}, [0, 0], []
        if not self._sb_ready or self.main_handle != old:   # μία φορά ανά εκτέλεση (ταχύτητα)
            try:
                self.status_bars = self.w.descendants(control_type="StatusBar")
            except Exception:
                self.status_bars = []
            self._sb_ready = True
        self.status_last = self._status_text()

    def _status_text(self):
        """Κείμενο της γραμμής κατάστασης του κύριου παραθύρου (αν έχει)."""
        parts = []
        for sb in self.status_bars:
            try:
                parts.append(_name(sb))
                parts += [_name(k) for k in sb.descendants()]
            except Exception:
                pass
        return " | ".join(dict.fromkeys(p.strip() for p in parts if p and p.strip()))

    def _check_status(self, step):
        st = self._status_text()
        if not st or st == self.status_last:
            return
        self.status_last = st
        t = _norm(st)
        if re.search(FATAL_WORDS, t):
            raise FatalAppError(f"[{step}] Γραμμή κατάστασης: {st}")
        if STATUS_BAR_ERRORS and re.search(self.error_re, t):
            log.error("[%s] Γραμμή κατάστασης: %s", step, st)
            raise AppError(f"[{step}] Γραμμή κατάστασης: {st}")
        log.info("[%s] Γραμμή κατάστασης: %s", step, st)
        self.recent.append(("ΚΑΤΑΣΤΑΣΗ", "Γραμμή κατάστασης", st))

    def _read_popup(self, hw):
        """Τίτλος, κείμενο και κουμπιά μηνύματος, από τα Windows (χωρίς εικόνα):
        πρώτα με UI Automation, συμπληρωματικά με Win32 (για παλιές εφαρμογές)."""
        title, texts, buttons = hw.window_text(), [], []
        try:
            u = Desktop(backend="uia").window(handle=hw.handle).wrapper_object()
            title = _name(u) or title
            for k in u.descendants():
                if _ctype(k) in ("Text", "Document") and _name(k).strip():
                    texts.append(_name(k).strip())
                elif _ctype(k) == "Button" and k.is_visible():
                    buttons.append(k)
        except Exception:
            pass
        if not texts or not buttons:
            for c in hw.descendants():
                if c.class_name() == "Button":
                    if not buttons and c.is_visible():
                        buttons.append(c)
                elif not texts and c.window_text().strip():
                    texts.append(c.window_text().strip())
        return title, " | ".join(dict.fromkeys(texts)), buttons

    def _settle(self, hw, timeout=1.5):
        """Περιμένει λίγο να «γεμίσει» ένα παράθυρο που μόλις άνοιξε (ίδιος αριθμός στοιχείων
        σε δύο διαδοχικές αναγνώσεις), ώστε να μη χαρακτηριστεί πριν φορτώσει."""
        last, end = None, time.time() + timeout
        while time.time() < end:
            try:
                n = len(Desktop(backend="uia").window(handle=hw.handle).wrapper_object()
                        .descendants())
            except Exception:
                try:
                    n = len(hw.descendants())
                except Exception:
                    return
            if n == last:
                return
            last = n
            _sleep(0.15)

    def window_kind(self, hw):
        """Τι είναι ένα παράθυρο που άνοιξε: "menu" (αναδυόμενο μενού ή λίστα), "form" (παράθυρο
        εργασίας με πεδία, λίστα ή πίνακα) ή "message" (μήνυμα: κείμενο και κουμπιά)."""
        try:
            cls = hw.class_name()
        except Exception:
            cls = ""
        if cls in MENU_CLASSES:
            return "menu"
        try:
            caption = bool(hw.has_style(WS_CAPTION))
        except Exception:
            caption = True
        try:
            u = Desktop(backend="uia").window(handle=hw.handle).wrapper_object()
            if _ctype(u) in MENU_TYPES:
                return "menu"
            items = False
            for k in u.descendants():
                ct = _ctype(k)
                if (ct in WORK_TYPES or (ct == "Edit" and not _readonly(k))) and k.is_visible():
                    return "form"
                items = items or ct in ("MenuItem", "ListItem", "TreeItem")
            if items and not caption:            # αναδυόμενο μενού/λίστα κάθε toolkit (WinForms, Delphi…)
                return "menu"
        except Exception:
            pass
        try:                                     # παλιές εφαρμογές: από τις κλάσεις των Windows
            for c in hw.descendants():
                c_cls = c.class_name().lower()
                if not c.is_visible():
                    continue
                if c_cls.startswith(WORK_CLASSES):
                    return "form"
                if c_cls == "edit" and not c.has_style(ES_READONLY):
                    return "form"
        except Exception:
            pass
        return "message"

    def _classify(self, title, body, buttons, answers):
        t = _norm(f"{title} {body}")
        if re.search(FATAL_WORDS, t):
            return "ΚΡΙΣΙΜΟ", None
        for text, answer in answers:          # απλό κείμενο που περιέχεται στο μήνυμα
            if _norm(text) in t:
                return "ΑΠΑΝΤΗΣΗ", answer
        if re.search(self.error_re, t):
            return "ΣΦΑΛΜΑ", None
        if any(_norm_label(_name(b)) in ("ναι", "yes", "οχι", "no") for b in buttons):
            return "ΕΡΩΤΗΣΗ", None
        return "ΠΛΗΡΟΦΟΡΙΑ", None

    @staticmethod
    def _press(hw, buttons, names, fallback_keys):
        for name in names:
            for b in buttons:
                if _norm_label(_name(b)) == _norm_label(name):
                    b.click_input()
                    return name
        hw.set_focus()
        send_keys(fallback_keys)
        return fallback_keys

    def _close_popup(self, hw, kind, answer, buttons):
        if kind == "ΑΠΑΝΤΗΣΗ":
            alias = {"ναι": "Yes", "οχι": "No"}.get(_norm_label(answer), answer)
            return self._press(hw, buttons, [answer, alias], "{ESC}")
        if kind == "ΕΡΩΤΗΣΗ":           # άγνωστη ερώτηση: ποτέ "Ναι" στα τυφλά
            return self._press(hw, buttons, ["Όχι", "No", "Άκυρο", "Cancel"], "{ESC}")
        return self._press(hw, buttons, ["OK", "Εντάξει", "Κλείσιμο", "Close"], "{ENTER}")

    def _input_idle(self):
        """True: η εφαρμογή περιμένει τον χρήστη (τελείωσε ό,τι έκανε)· False: δουλεύει ακόμα·
        None: δεν μετριέται (τότε το ρομπότ κρατά την πλήρη αναμονή)."""
        try:
            k32, u32 = ctypes.windll.kernel32, ctypes.windll.user32
            if not self._hproc:
                self._hproc = (k32.OpenProcess(0x0400 | 0x00100000, False, self.pid)
                               or k32.OpenProcess(0x1000 | 0x00100000, False, self.pid))
            if not self._hproc:
                return None
            r = u32.WaitForInputIdle(self._hproc, 0)
            return True if r == 0 else False if r == 258 else None   # 258 = WAIT_TIMEOUT
        except Exception:
            return None

    def _late_message_guard(self, new):
        """Ποιότητα πάνω από ταχύτητα: αν εμφανιστεί νέο παράθυρο μέσα στον χρόνο που η έξυπνη αναμονή
        είχε κόψει (δηλαδή η πλήρης αναμονή θα το είχε πιάσει στο σωστό βήμα), η έξυπνη αναμονή
        απενεργοποιείται για την υπόλοιπη εκτέλεση."""
        global SMART_WAIT
        if not self.cut_window or not new:
            return
        if time.time() > self.cut_window[1] + 0.5:
            self.cut_window = None
            return
        self.cut_window = None
        if SMART_WAIT:
            SMART_WAIT = False
            note = ("Η έξυπνη αναμονή απενεργοποιήθηκε: η εφαρμογή έβγαλε μήνυμα με καθυστέρηση, αφού "
                    "είχε δείξει ότι τελείωσε. Για αυτή την εφαρμογή βάλτε στο YAML  settings: "
                    "{smart_wait: false}.")
            NOTES.append(note)
            log.warning(note)

    def check_messages(self, step, wait=None, answers=None, smart=True):
        """Αν άνοιξε μήνυμα: το διαβάζει, το καταγράφει και το κλείνει. Σηκώνει AppError για
        σφάλμα/άγνωστη ερώτηση, FatalAppError για κρίσιμο σφάλμα. Επιστρέφει τα μηνύματα.
        Αναμονή έως wait δευτ.· όσο η εφαρμογή δείχνει κλεψύδρα ή «δεν αποκρίνεται», περιμένει κι
        άλλο (έως HANG_TIMEOUT). Με SMART_WAIT συνεχίζει νωρίτερα μόνο αν τα Windows επιβεβαιώνουν
        ότι η εφαρμογή περιμένει τον χρήστη επί QUIET_TIME δευτ.· το υπόλοιπο της αναμονής ελέγχεται
        στο τέλος της εγγραφής (pending_until), ώστε να μη χαθεί μήνυμα."""
        answers = self.answers if answers is None else answers
        messages = []
        self.wait_responsive(step)
        wait = WAIT_AFTER_FIELD if wait is None else wait
        t_start = time.time()
        deadline = t_start + wait
        smart = smart and SMART_WAIT and wait >= 1
        gone = False
        for _ in range(10):                      # έως 10 διαδοχικά μηνύματα
            if not self.app.is_process_running():
                if self.closing:                 # βήμα closes_app: το κλείσιμο είναι αναμενόμενο
                    gone = True
                    break
                raise FatalAppError(f"[{step}] Η εφαρμογή έκλεισε")
            quiet_since = time.time()
            while True:
                new = [w for w in self._top_windows() if w.handle not in self.baseline]
                now = time.time()
                if new or now >= deadline:
                    break
                if wait >= 1:
                    idle = self._input_idle() if smart else None
                    if idle is False or _is_hung(self.main_handle) or _cursor_busy():
                        quiet_since = now        # δουλεύει ακόμα: περιμένει περισσότερο
                        deadline = min(max(deadline, now + 0.5), t_start + HANG_TIMEOUT)
                    elif idle is None:
                        smart = False            # δεν μετριέται: πλήρης αναμονή όπως πάντα
                    elif now - quiet_since >= QUIET_TIME:
                        self.pending_until = max(self.pending_until, deadline)
                        self.cut_window = (now, deadline)
                        break
                _sleep(min(0.1, max(0.0, deadline - now)))
            if not new:
                break
            shown, menu_open = 0, False
            self._late_message_guard(new)
            for hw in new:
                self._settle(hw)
                title, body, buttons = self._read_popup(hw)
                kind, answer = self._classify(title, body, buttons, answers)
                if kind != "ΚΡΙΣΙΜΟ":
                    wkind = self.window_kind(hw)
                    if wkind != "message":       # μενού ή φόρμα: μένει ανοιχτό για τα επόμενα βήματα
                        self.baseline.add(hw.handle)
                        if wkind == "form":
                            log.info("[%s] άνοιξε παράθυρο «%s»", step, title)
                        menu_open = menu_open or wkind == "menu"
                        continue
                shown += 1
                if SCREENSHOT_ON_MESSAGE:
                    fn = f"msg_{datetime.datetime.now():%Y%m%d_%H%M%S_%f}.png"
                    try:
                        hw.capture_as_image().save(_out(fn))
                        self.shots.append(fn)
                    except Exception:
                        pass
                pressed = self._close_popup(hw, kind, answer, buttons)
                level = logging.INFO if kind in ("ΠΛΗΡΟΦΟΡΙΑ", "ΑΠΑΝΤΗΣΗ") else logging.ERROR
                log.log(level, "[%s] %s: «%s» %s -> πάτησα %s", step, kind, title, body, pressed)
                messages.append((kind, title, body))
            if not shown:                        # άνοιξε μόνο μενού/φόρμα: κανένα μήνυμα ακόμα
                if menu_open or time.time() >= deadline:
                    break
                continue
            _sleep(PAUSE)
            deadline = time.time() + 1           # μετά από μήνυμα, ελέγχει 1 δευτ. για επόμενο
        else:
            raise FatalAppError(f"[{step}] Τα μηνύματα δεν κλείνουν")

        self.recent += messages
        kinds = {m[0] for m in messages}
        text = " || ".join(f"{k}: {t} {b}".strip() for k, t, b in messages)
        if "ΚΡΙΣΙΜΟ" in kinds:
            raise FatalAppError(f"[{step}] {text}")
        if kinds & {"ΣΦΑΛΜΑ", "ΕΡΩΤΗΣΗ"}:
            raise AppError(f"[{step}] {text}")
        if not gone and not (self.closing and not self.app.is_process_running()):
            self._check_status(step)             # η γραμμή κατάστασης δεν υπάρχει πια αν η εφαρμογή έκλεισε
        return messages

    def cleanup(self, steps, row):
        """Βήματα καθαρισμού μετά από σφάλμα (on_error στο YAML). Κάθε ερώτηση απαντιέται
        "Όχι", ώστε να μην αποθηκευτεί μισή εγγραφή, εκτός από όσες ορίζει το on_error_answers
        (π.χ. «Θέλετε σίγουρα να ακυρώσετε;»: «Ναι»)."""
        saved, self.answers = self.answers, list(self.cleanup_answers)
        try:
            for step in steps:
                try:
                    self.do(step, row)
                except FatalAppError:
                    raise
                except (AppError, LookupError):
                    pass
        finally:
            self.answers = saved


# ============================================================================ Εκτέλεση
ACTIONS = ("click", "right_click", "double_click", "fill", "type", "keys", "menu", "wait", "wait_for",
           "expect", "capture", "expect_value", "screenshot", "scroll", "scroll_to", "for_each_line")
STEP_OPTIONS = ("optional", "timeout", "saves", "expect_error", "closes_app", "then")
EXPECT_ERROR_ACTIONS = ("click", "right_click", "double_click", "type", "keys", "menu", "fill")
CLOSES_APP_ACTIONS = ("click", "double_click", "keys", "menu")
THEN_TIMEOUT = 30                # δευτ.: πόσο περιμένει το then: να ισχύσει (όσο και το wait_for)
THEN_POLL = 0.3                  # δευτ. ανάμεσα σε δύο ελέγχους του then:
THEN_TIMEOUT_MAX = 3600          # δευτ.: μεγαλύτερο then: timeout που δέχεται
THEN_KEYS = ("window", "closed", "shows", "gone", "enabled", "value", "timeout")
ABSENT_POLLS = 2                 # «χάθηκε / έκλεισε»: τόσοι συνεχόμενοι έλεγχοι χωρίς αυτό
WINDOW_TYPES = ("Window",)       # φόρμα-παράθυρο μέσα στο κύριο παράθυρο (MDI)


def _blank(x):
    return isinstance(x, str) and not x.strip()


def _then_resolve(then, resolve):
    """Κάθε στόχος του then (τίτλος, κείμενο, εντοπιστής, ετικέτα του value) περνά από το
    resolve, π.χ. @όνομα της αποθήκης στοιχείων -> εντοπιστής. Νέο αντικείμενο, όχι αλλαγή."""
    if not isinstance(then, dict):
        return resolve(then)
    out = {}
    for k, v in then.items():
        if k == "timeout":
            out[k] = v
        elif k == "value" and isinstance(v, dict):
            vals = {}
            for lab, exp in v.items():
                r = resolve(lab)
                if r is None or isinstance(r, (dict, list, bool)):
                    raise ValueError(f"το then: value θέλει ετικέτα ή εντοπιστή, όχι «{lab}»")
                vals[r] = exp
            out[k] = vals
        elif isinstance(v, list):
            out[k] = [resolve(x) for x in v]
        else:
            out[k] = resolve(v)
    return out


def _then_for_row(then, row):
    """Το then με τις τιμές της εγγραφής (${στήλη}). Ό,τι ήρθε κενό από το CSV βγαίνει (η στήλη
    ελέγχεται μόνο όπου έχει τιμή)· σκέτο "" γραμμένο στο YAML μένει (= το πεδίο πρέπει να είναι
    κενό). None αν δεν μένει κανένας έλεγχος."""
    if not isinstance(then, dict):
        s = _subst(then, row)
        return None if _blank(s) else s
    out = {}
    for k, v in then.items():
        if k == "value" and isinstance(v, dict):
            vals = {}
            for lab, exp in v.items():
                lab2, exp2 = _subst(lab, row), _subst(exp, row)
                from_csv = isinstance(exp, str) and "${" in exp
                if not (_blank(lab2) or (from_csv and _blank(exp2))):
                    vals[lab2] = exp2
            v = vals or None
        elif isinstance(v, list):
            v = [x for x in (_subst(x, row) for x in v) if not _blank(x)] or None
        else:
            v = _subst(v, row)
            v = None if _blank(v) else v
        if v is not None:
            out[k] = v
    return out if set(out) - {"timeout"} else None


def _then_conditions(then):
    """then: -> [(είδος, τιμή)]. Σκέτο κείμενο = shows. Λίστα τιμών = πρέπει να ισχύουν όλες."""
    if isinstance(then, (str, int, float)) and not isinstance(then, bool):
        if str(then).strip() == "":
            raise ValueError("το then είναι κενό")
        return [("shows", str(then))]
    if not isinstance(then, dict) or not then:
        raise ValueError("το then θέλει κείμενο ή {" + "|".join(THEN_KEYS[:-1]) + ": …}")
    out = []
    for k, v in then.items():
        if k not in THEN_KEYS:
            raise ValueError(f"άγνωστο «{k}» στο then· γίνονται: {', '.join(THEN_KEYS)}")
        if k == "timeout":
            continue
        if k == "value":
            if not isinstance(v, dict) or not v:
                raise ValueError("το then: value θέλει  {«ετικέτα»: «τιμή»}")
            out += [("value", (str(lab), "" if exp is None else str(exp))) for lab, exp in v.items()]
            continue
        for x in (v if isinstance(v, list) else [v]):
            if x is None or isinstance(x, (dict, list, bool)) or str(x).strip() == "":
                raise ValueError(f"το then: {k} θέλει όνομα ή κείμενο, όχι «{x}»")
            out.append((k, str(x)))
    if not out:
        raise ValueError("το then δεν έχει κανέναν έλεγχο")
    return out


def _then_timeout(then):
    """Το timeout μέσα στο then (δευτ., 0 έως THEN_TIMEOUT_MAX), αλλιώς None."""
    if not isinstance(then, dict) or then.get("timeout") is None:
        return None
    raw = then["timeout"]
    try:
        t = None if isinstance(raw, bool) else float(str(raw).strip().replace(",", "."))
    except ValueError:
        t = None
    if t is None or not math.isfinite(t) or not 0 <= t <= THEN_TIMEOUT_MAX:
        raise ValueError(f"το then: timeout θέλει δευτερόλεπτα 0-{THEN_TIMEOUT_MAX}, όχι «{raw}»")
    return t


def _then_text(kind, v):
    """Ένας έλεγχος του then σε μία φράση (log, αναφορά)."""
    if kind == "value":
        return f"«{v[0]}» = «{v[1]}»"
    return {"window": "άνοιξε «{}»", "closed": "έκλεισε «{}»", "shows": "φαίνεται «{}»",
            "gone": "χάθηκε «{}»", "enabled": "ενεργό «{}»"}[kind].format(v)


def _then_error(then, opts, objects=None):
    """Έλεγχος μορφής του then πριν από την εκτέλεση ("" = σωστό). Με expect_error: «${στήλη}»
    επιτρέπεται: ελέγχεται μόνο στις εγγραφές όπου η στήλη είναι κενή (δεν περιμένουν σφάλμα)."""
    err = opts.get("expect_error")
    if opts.get("closes_app") or (err not in (None, "") and "${" not in str(err)):
        return ("το then δεν συνδυάζεται με closes_app ούτε με σταθερό expect_error "
                "(με expect_error: «${στήλη}» γίνεται, και ελέγχεται όπου η στήλη είναι κενή)")

    def resolve(x):
        return x if isinstance(x, str) and "${" in x else _obj(objects, x)
    try:
        then = _then_resolve(then, resolve)
        conds = _then_conditions(then)
        t = then.get("timeout") if isinstance(then, dict) else None
        if not (isinstance(t, str) and "${" in t):
            _then_timeout(then)
    except (TypeError, ValueError) as e:
        return str(e)
    for kind, v in conds:
        target = v[0] if kind == "value" else v
        if kind in ("gone", "enabled", "value") and "${" not in target:
            try:
                _parse_locator(target)
            except ValueError as e:
                return f"then: {kind}: {e}"
    return ""
SCROLL_NO_CHANGE = -1            # UIA_ScrollPatternNoScroll: αυτή η κατεύθυνση μένει όπως είναι
SCROLL_TOLERANCE = 1.0           # μονάδες %: πόσο μπορεί να απέχει η θέση που έφτασε η λίστα
SCROLL_PARENT_DEPTH = 4          # από το στοιχείο του εντοπιστή έως αυτό που κυλάει
SCROLL_SETTLE_TIMEOUT = 2.0      # δευτ.: λίστες WPF/Qt/εικονικές φτάνουν στη θέση με καθυστέρηση


def _pct_value(x):
    """Ποσοστό θέσης κύλισης 0-100 (δέχεται «60,1» και «60.1%»)· None = χωρίς αλλαγή."""
    if x is None:
        return None
    try:
        if isinstance(x, bool):
            raise ValueError
        p = float(str(x).strip().rstrip("%").replace(",", "."))
    except ValueError:
        raise ValueError(f"η θέση κύλισης θέλει ποσοστό 0-100, όχι «{x}»") from None
    if not 0 <= p <= 100:
        raise ValueError(f"η θέση κύλισης θέλει ποσοστό 0-100, όχι «{x}»")
    return p


def _scroll_pair(val):
    """Τιμή του scroll_to -> (οριζόντια %, κάθετη %). Σκέτος αριθμός = κάθετη θέση."""
    if isinstance(val, (list, tuple)):
        if len(val) != 2:
            raise ValueError(f"η θέση κύλισης θέλει [οριζόντια, κάθετη], όχι {val!r}")
        h, v = (_pct_value(x) for x in val)
    else:
        h, v = None, _pct_value(val)
    if h is None and v is None:
        raise ValueError("η θέση κύλισης είναι κενή")
    return h, v


def _scroll_to_error(arg):
    """Έλεγχος μορφής του scroll_to πριν από την εκτέλεση ("" = σωστό)."""
    if not isinstance(arg, dict) or not arg:
        return ('το scroll_to θέλει  «εντοπιστής»: θέση %, π.χ. '
                '{"type:List and name:Items View": 60.1}')
    for k, v in arg.items():
        if "${" in str(v):               # τιμή από το CSV: ελέγχεται στην εκτέλεση
            continue
        try:
            _scroll_pair(v)
        except ValueError as e:
            return f"scroll_to «{k}»: {e}"
    return ""


def _scrollable(el):
    """Το ίδιο το στοιχείο ή ο πλησιέστερος «γονιός» του που κυλάει (ScrollPattern), αλλιώς None."""
    for _ in range(SCROLL_PARENT_DEPTH):
        if el is None:
            return None
        try:
            sp = el.iface_scroll
            if sp.CurrentVerticallyScrollable or sp.CurrentHorizontallyScrollable:
                return el
        except Exception:
            pass
        try:
            el = el.parent()
        except Exception:
            return None
    return None


def _pct_text(h, v):
    """(οριζόντια, κάθετη) -> «κάθετα 60.1%, οριζόντια 0%»."""
    parts = ([f"κάθετα {v:g}%"] if v is not None else []) + \
            ([f"οριζόντια {h:g}%"] if h is not None else [])
    return ", ".join(parts) or "χωρίς αλλαγή"


def _split_step(step):
    """Βήμα -> (ενέργεια, τιμή, επιλογές). Κάθε βήμα έχει ΜΙΑ ενέργεια και προαιρετικά επιλογές."""
    if not isinstance(step, dict) or not step:
        raise ValueError(f"Κάθε βήμα πρέπει να είναι 'ενέργεια: τιμή', όχι {step!r}")
    unknown = [k for k in step if k not in ACTIONS and k not in STEP_OPTIONS]
    if unknown:
        raise ValueError(f"Άγνωστη ενέργεια «{unknown[0]}» στο βήμα {step!r}. Ενέργειες: "
                         f"{', '.join(ACTIONS)}· επιλογές βήματος: {', '.join(STEP_OPTIONS)}")
    acts = [k for k in step if k in ACTIONS]
    if len(acts) != 1:
        raise ValueError(f"Κάθε βήμα πρέπει να έχει ΜΙΑ ενέργεια, όχι {step!r}")
    return acts[0], step[acts[0]], {k: step[k] for k in step if k in STEP_OPTIONS}


def _describe(step):
    if not isinstance(step, dict):
        return str(step)
    if "for_each_line" in step:
        return "for_each_line"
    return ", ".join(f"{k}: {v}" for k, v in step.items())


def _has_saves(steps):
    """Έχει οριστεί βήμα αποθήκευσης (saves: true);"""
    for st in steps or []:
        if isinstance(st, dict):
            if st.get("saves"):
                return True
            if isinstance(st.get("for_each_line"), list) and _has_saves(st["for_each_line"]):
                return True
    return False


def _closes_app_error(opts, action, where, n, total):
    """closes_app: μόνο true, μόνο στο τελευταίο βήμα του steps, μόνο σε ενέργεια που κλείνει."""
    if opts["closes_app"] is not True:
        return f"το closes_app θέλει  true, όχι «{opts['closes_app']}»"
    if where != "steps" or n != total:
        return ("το closes_app μπαίνει μόνο στο τελευταίο βήμα του steps (στο βήμα που κλείνει την "
                "εφαρμογή στο τέλος κάθε εγγραφής)")
    if action not in CLOSES_APP_ACTIONS:
        return (f"το closes_app μπαίνει σε βήμα που μπορεί να κλείσει την εφαρμογή "
                f"({', '.join(CLOSES_APP_ACTIONS)}), όχι σε «{action}»")
    if "expect_error" in opts or opts.get("optional"):
        return "το closes_app δεν συνδυάζεται με expect_error ή optional"
    return ""


def _closes_app(steps):
    """Το τελευταίο βήμα κλείνει την εφαρμογή (closes_app: true);"""
    return bool(steps) and isinstance(steps[-1], dict) and steps[-1].get("closes_app") is True


def _check_steps(steps, objects, where="steps"):
    """Έλεγχος της μορφής των βημάτων πριν από οποιαδήποτε εκτέλεση: ενέργειες, επιλογές,
    εντοπιστές και ονόματα της αποθήκης στοιχείων (@...)."""
    errors = []
    if steps is None:
        return errors
    if not isinstance(steps, list):
        return [f"Το {where} πρέπει να είναι λίστα βημάτων"]
    for n, st in enumerate(steps, start=1):
        try:
            action, arg, opts = _split_step(st)
        except ValueError as e:
            errors.append(f"{where}, βήμα {n}: {e}")
            continue
        if action == "for_each_line":
            if "then" in opts:
                errors.append(f"{where}, βήμα {n}: το then δεν μπαίνει στο for_each_line· βάλ' το "
                              "στο βήμα μέσα του που πρέπει να ελεγχθεί")
            errors += _check_steps(arg, objects, f"{where}, βήμα {n} (for_each_line)")
            continue
        if opts.get("timeout") is not None:
            try:
                float(opts["timeout"])
            except (TypeError, ValueError):
                errors.append(f"{where}, βήμα {n}: το timeout θέλει δευτερόλεπτα, όχι «{opts['timeout']}»")
        if "expect_error" in opts:
            if action not in EXPECT_ERROR_ACTIONS:
                errors.append(f"{where}, βήμα {n}: το expect_error μπαίνει σε βήμα που μπορεί να βγάλει "
                              f"σφάλμα ({', '.join(EXPECT_ERROR_ACTIONS)}), όχι σε «{action}»")
            elif not isinstance(opts["expect_error"], (str, int, float)) or isinstance(opts["expect_error"], bool):
                errors.append(f"{where}, βήμα {n}: το expect_error θέλει το κείμενο του σφάλματος "
                              f"(ή «${{στήλη}}»), όχι «{opts['expect_error']}»")
        if "closes_app" in opts:
            err = _closes_app_error(opts, action, where, n, len(steps))
            if err:
                errors.append(f"{where}, βήμα {n}: {err}")
        if "then" in opts:
            err = _then_error(opts["then"], opts, objects)
            if err:
                errors.append(f"{where}, βήμα {n}: {err}")
        targets = []
        if action in ("click", "right_click", "double_click"):
            targets = [(arg, False)]
        elif action == "wait_for":
            targets = [(arg, True)]
        elif action in ("fill", "expect_value", "capture"):
            if not isinstance(arg, dict):
                errors.append(f"{where}, βήμα {n}: το {action} θέλει  «ετικέτα»: «τιμή»")
                continue
            targets = [(v if action == "capture" else k, True) for k, v in arg.items()]
        elif action == "scroll_to":
            err = _scroll_to_error(arg)
            if err:
                errors.append(f"{where}, βήμα {n}: {err}")
                continue
            targets = [(k, True) for k in arg]
        for t, need_text in targets:
            try:
                v = _obj(objects, t)
                if need_text and not isinstance(v, str):
                    raise ValueError(f"το «{t}» πρέπει να είναι όνομα/εντοπιστής, όχι θέση [x, y]")
                if isinstance(v, str) and "${" not in v:
                    _parse_locator(v)
            except ValueError as e:
                errors.append(f"{where}, βήμα {n}: {e}")
    return errors


def _warnings(cfg):
    out = []
    if not _has_saves(cfg.get("steps")):
        out.append("Δεν έχει οριστεί βήμα αποθήκευσης (saves: true στο κλικ που αποθηκεύει). Αν η "
                   "εργασία αποθηκεύει, βάλτε το: χωρίς αυτό δεν γίνεται αυτόματη επανάληψη, και το "
                   "--resume δεν ξανατρέχει εγγραφές που απέτυχαν (τις σημειώνει ΕΛΕΓΧΟΣ). Αν δεν "
                   "αποθηκεύει τίποτα (π.χ. δοκιμή ή ανάγνωση τιμών), αγνοήστε αυτή την προειδοποίηση.")
    if isinstance(cfg.get("steps"), list) and _closes_app(cfg["steps"]) and not cfg.get("start"):
        out.append("Το τελευταίο βήμα κλείνει την εφαρμογή (closes_app) αλλά δεν υπάρχει start: για να "
                   "ξανανοίξει: θα τρέξει μόνο η 1η εγγραφή, οι επόμενες θα σταματήσουν ως ΚΡΙΣΙΜΟ.")
    return out


def _capture_columns(steps):
    """Οι στήλες που γεμίζουν τα βήματα capture (και μέσα σε for_each_line)."""
    cols = []
    for st in steps or []:
        if isinstance(st, dict):
            if isinstance(st.get("capture"), dict):
                cols += [str(c) for c in st["capture"] if str(c) not in cols]
            if isinstance(st.get("for_each_line"), list):
                cols += [c for c in _capture_columns(st["for_each_line"]) if c not in cols]
    return cols


def _checks_text(bot):
    ok, unread = bot.checks
    text = f"{ok} τιμές επιβεβαιώθηκαν"
    if unread:
        names = ", ".join(dict.fromkeys(bot.unreadable))
        text += f", {unread} δεν διαβάζονται ({names[:120]})"
    return text


def _group(rows, key):
    """Ομαδοποιεί τις γραμμές του CSV ανά τιμή της στήλης key (κρατώντας τη σειρά)."""
    if key and rows and key not in rows[0]:
        raise ValueError(f"Η στήλη group_by «{key}» δεν υπάρχει στο CSV")
    groups = {}
    for n, r in enumerate(rows):
        groups.setdefault(r[key] if key else n, []).append(r)
    return list(groups.values())


SETTINGS = ("PAUSE", "WAIT_AFTER_FIELD", "WAIT_AFTER_CLICK", "FIND_TIMEOUT", "SCREENSHOT_ON_MESSAGE",
            "VERIFY_VALUES", "STATUS_BAR_ERRORS", "HANG_TIMEOUT", "RETRIES", "EMERGENCY_STOP",
            "SCREENSHOT_ON_ERROR", "NOTIFY", "OPTIONAL_TIMEOUT", "SMART_WAIT", "QUIET_TIME", "HUMAN_PACE", "START_CHECK")


class NotReady(ValueError):
    """Η εφαρμογή δεν είναι έτοιμη για εκτέλεση (π.χ. ανοιχτή φόρμα από προηγούμενη φορά)."""


class DataError(Exception):
    """Τα δεδομένα δεν περνούν τον έλεγχο των parameters: δεν εκτελείται τίποτα."""
    def __init__(self, errors):
        super().__init__("\n".join(errors))
        self.errors = errors


def _load_objects(spec, base):
    """Αποθήκη στοιχείων (όπως το object repository του TagUI): objects: αρχείο YAML (ή λίστα
    αρχείων) δίπλα στο steps, ή κατευθείαν {όνομα: εντοπιστής}. Στα βήματα γράφεται «@όνομα».
    Επιστρέφει ({όνομα: εντοπιστής ή [x, y]}, [αρχεία])."""
    objs, files = {}, []
    for it in (spec if isinstance(spec, list) else [spec] if spec else []):
        if isinstance(it, dict):
            data = it
        else:
            path = str(it) if os.path.isabs(str(it)) else os.path.join(base, str(it))
            if not os.path.exists(path):
                raise ValueError(f"Δεν βρέθηκε το αρχείο στοιχείων «{it}»")
            with open(path, encoding="utf-8") as f:
                data = yaml.safe_load(f) or {}
            files.append(path)
        if not isinstance(data, dict):
            raise ValueError("Η αποθήκη στοιχείων πρέπει να έχει τη μορφή  Όνομα: εντοπιστής")
        for k, v in data.items():
            if not (isinstance(v, str) or (isinstance(v, list) and len(v) == 2)):
                raise ValueError(f"Αποθήκη στοιχείων, «{k}»: θέλει όνομα/εντοπιστή ή θέση [x, y]")
            if isinstance(v, str):
                _parse_locator(v)
            objs[str(k)] = v
    return objs, files


def _cell(v):
    """Τιμή κελιού Excel -> κείμενο όπως θα το έγραφε ο χρήστης (ημερομηνία 05/12/2026, 3 όχι 3.0)."""
    if v is None:
        return ""
    if isinstance(v, datetime.datetime):
        return v.strftime("%d/%m/%Y" if (v.hour, v.minute, v.second) == (0, 0, 0) else "%d/%m/%Y %H:%M")
    if isinstance(v, datetime.date):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, bool):
        return "ΝΑΙ" if v else "ΟΧΙ"
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else format(v, ".15g")
    return str(v)


def _read_rows(data_file, sheet=None):
    """Οι γραμμές των δεδομένων: CSV με ; ή Excel (.xlsx/.xlsm, προαιρετικά συγκεκριμένο φύλλο)."""
    ext = os.path.splitext(data_file)[1].lower()
    if ext == ".xls":
        raise ValueError("Παλιό αρχείο .xls: αποθηκεύστε το από το Excel ως .xlsx ή CSV")
    if ext not in (".xlsx", ".xlsm"):
        with open(data_file, encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f, delimiter=";"))
    try:
        import openpyxl
    except ImportError:
        raise ValueError("Για αρχεία Excel χρειάζεται: python -m pip install openpyxl")
    wb = openpyxl.load_workbook(data_file, read_only=True, data_only=True)
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise ValueError(f"Δεν υπάρχει φύλλο «{sheet}». Φύλλα: {', '.join(wb.sheetnames)}")
            ws = wb[sheet]
        else:
            ws = wb.worksheets[0]
        header, rows = None, []
        for r in ws.iter_rows(values_only=True):
            vals = [_cell(v) for v in r]
            if header is None:
                if any(v.strip() for v in vals):
                    header = [v.strip() for v in vals]
                continue
            if not any(v.strip() for v in vals):
                continue
            rows.append({h: (vals[i] if i < len(vals) else "") for i, h in enumerate(header) if h})
    finally:
        wb.close()
    if header is None:
        raise ValueError(f"Το φύλλο «{ws.title}» του {os.path.basename(data_file)} είναι άδειο")
    dup = sorted({h for h in header if h and header.count(h) > 1})
    if dup:
        raise ValueError(f"Το Excel έχει διπλές στήλες: {', '.join(dup)}")
    return rows


def _load(steps_file, data_file=None, sheet=None):
    with open(steps_file, encoding="utf-8") as f:
        cfg = yaml.safe_load(f)
    if not isinstance(cfg, dict) or "steps" not in cfg:
        raise ValueError(f"Το {steps_file} δεν έχει steps")
    cfg["_objects"], cfg["_object_files"] = _load_objects(
        cfg.get("objects"), os.path.dirname(os.path.abspath(steps_file)))
    rows = _read_rows(data_file, sheet or cfg.get("sheet")) if data_file else [{}]
    return cfg, rows, _group(rows, cfg.get("group_by"))


# ============================================================================ Παράμετροι
DATE_INPUTS = ("%d/%m/%y", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y-%m-%d")
PARAM_TYPES = ("text", "number", "date", "choice")


def _param_defs(cfg):
    """Οι παράμετροι του YAML ως {όνομα: ρυθμίσεις} (κενό αν δεν έχουν οριστεί)."""
    defs = cfg.get("parameters") or {}
    if not isinstance(defs, dict):
        raise ValueError("Το parameters πρέπει να έχει τη μορφή  Όνομα: {ask: ..., type: ...}")
    return {str(k): (v or {}) for k, v in defs.items()}


def _check_value(spec, raw):
    """Ελέγχει και κανονικοποιεί μία τιμή παραμέτρου. Επιστρέφει (τιμή, σφάλμα ή None)."""
    v = "" if raw is None else str(raw).strip()
    if v == "" and spec.get("default") not in (None, ""):
        d = str(spec["default"])
        v = (datetime.date.today().strftime(spec.get("format", "%d/%m/%Y"))
             if d.lower() == "today" else d)
    if v == "":
        return v, ("λείπει (υποχρεωτικό)" if spec.get("required", True) else None)
    typ = spec.get("type", "text")
    if typ == "date" and _norm(v) in ("today", "σημερα"):
        v = datetime.date.today().strftime("%d/%m/%Y")
    if typ not in PARAM_TYPES:
        return v, f"άγνωστος τύπος «{typ}» (επιτρέπονται: {', '.join(PARAM_TYPES)})"
    if typ == "number":
        if not re.fullmatch(r"-?\d+([.,]\d+)?", v):
            return v, f"«{v}» δεν είναι αριθμός"
        num = float(v.replace(",", "."))
        if spec.get("min") is not None and num < float(spec["min"]):
            return v, f"«{v}» είναι μικρότερο από {spec['min']}"
        if spec.get("max") is not None and num > float(spec["max"]):
            return v, f"«{v}» είναι μεγαλύτερο από {spec['max']}"
        if spec.get("decimal") in (",", "."):
            v = v.replace(",", spec["decimal"]).replace(".", spec["decimal"])
    elif typ == "date":
        for fmt in DATE_INPUTS:
            try:
                d = datetime.datetime.strptime(v, fmt).date()
                break
            except ValueError:
                continue
        else:
            return v, f"«{v}» δεν είναι ημερομηνία (π.χ. 05/12/2026)"
        if d.year < 1900:
            return v, f"«{v}» δεν είναι έγκυρη ημερομηνία"
        v = d.strftime(spec.get("format", "%d/%m/%Y"))
    elif typ == "choice":
        choices = [str(c) for c in (spec.get("choices") or [])]
        match = [c for c in choices if _norm_label(c) == _norm_label(v)]
        if not match:
            return v, f"«{v}» δεν είναι μία από: {', '.join(choices)}"
        v = match[0]
    if spec.get("pattern") and not re.fullmatch(str(spec["pattern"]), v):
        ex = f" (π.χ. {spec['example']})" if spec.get("example") else ""
        return v, f"«{v}» δεν έχει τη σωστή μορφή{ex}"
    return v, None


def _refs(obj):
    """Όλα τα ${όνομα} που χρησιμοποιούν τα βήματα."""
    if isinstance(obj, dict):
        return set().union(*(_refs(v) for v in obj.values())) if obj else set()
    if isinstance(obj, list):
        return set().union(*(_refs(v) for v in obj)) if obj else set()
    if isinstance(obj, str):
        return {m.strip() for m in re.findall(r"\$\{([^}]+)\}", obj)} - {"#"}
    return set()


TOP_KEYS = ("app", "start", "group_by", "sheet", "objects", "settings", "error_words", "parameters",
            "no_verify", "answers", "on_error_answers", "steps", "on_error")


def validate(cfg, rows, records):
    """Ελέγχει τα δεδομένα με βάση τα parameters του YAML: εφαρμόζει προεπιλογές (default),
    κανονικοποιεί ημερομηνίες/αριθμούς/επιλογές και επιστρέφει (records, λίστα σφαλμάτων)."""
    defs = _param_defs(cfg)
    columns = set(rows[0].keys()) if rows and rows[0] else set()
    objects = cfg.get("_objects") or {}
    errors = _check_steps(cfg.get("steps"), objects) + _check_steps(cfg.get("on_error"), objects, "on_error")
    unknown = [k for k in cfg if not str(k).startswith("_") and k not in TOP_KEYS]
    errors += [f"Άγνωστο κλειδί «{k}» στο YAML (ορθογραφικό λάθος;). Επιτρέπονται: {', '.join(TOP_KEYS)}"
               for k in unknown]
    for k in ("answers", "on_error_answers"):
        if cfg.get(k) is not None and not isinstance(cfg.get(k), dict):
            errors.append(f"Το {k} θέλει τη μορφή  \"κείμενο ερώτησης\": \"κουμπί\"")
    errors += [f"Τα βήματα χρησιμοποιούν ${{{r}}}, αλλά δεν υπάρχει παράμετρος ή στήλη «{r}»"
               for r in sorted(_refs([cfg.get("steps"), cfg.get("on_error")]) - set(defs) - columns)]
    grouped = bool(cfg.get("group_by"))
    out = []
    for i, lines in enumerate(records, start=1):
        new_lines = []
        for j, line in enumerate(lines, start=1):
            nl = dict(line)
            for name, spec in defs.items():
                is_line = bool(spec.get("line"))
                if j > 1 and not is_line:               # κεφαλίδα: ίδια τιμή σε όλες τις γραμμές
                    raw, first = str(line.get(name) or "").strip(), str(lines[0].get(name) or "").strip()
                    if raw not in ("", first):
                        errors.append(f"Εγγραφή {i}, «{name}»: διαφορετική τιμή στη γραμμή {j} "
                                      f"(«{raw}» αντί «{first}»)")
                    nl[name] = new_lines[0][name]
                    continue
                v, err = _check_value(spec, line.get(name))
                nl[name] = v
                if err:
                    where = f"Εγγραφή {i}" + (f", γραμμή {j}" if is_line and grouped else "")
                    errors.append(f"{where}, «{name}»: {err}")
            new_lines.append(nl)
        out.append(new_lines)
    return out, errors


def check(steps_file, data_file=None, max_lines=20, live=False, sheet=None):
    """Έλεγχος δεδομένων ΧΩΡΙΣ να αγγίξει την εφαρμογή: σύνοψη για επιβεβαίωση + σφάλματα.
    live=True: και αναζήτηση των στοιχείων των βημάτων στην ανοιχτή εφαρμογή, χωρίς κλικ."""
    cfg, rows, records = _load(steps_file, data_file, sheet)
    raw_records = records
    records, errors = validate(cfg, rows, records)
    defs = _param_defs(cfg)
    head = [n for n, s in defs.items() if not s.get("line")]
    line_p = [n for n, s in defs.items() if s.get("line")]
    total = sum(len(r) for r in records)
    print(f"Εφαρμογή: {cfg.get('app')}\nΕγγραφές: {len(records)}"
          + (f" (σύνολο γραμμών: {total})" if cfg.get("group_by") else ""))
    for i, lines in enumerate(records, start=1):
        h = " | ".join(f"{n}={lines[0].get(n, '')}" for n in head) or "(χωρίς παραμέτρους κεφαλίδας)"
        print(f"Εγγραφή {i}: {h}" + (f" | {len(lines)} γραμμές" if cfg.get("group_by") else ""))
        if line_p and cfg.get("group_by"):
            for j, ln in enumerate(lines[:max_lines], start=1):
                print(f"   {j}. " + " | ".join(f"{n}={ln.get(n, '')}" for n in line_p))
            if len(lines) > max_lines:
                print(f"   ... και {len(lines) - max_lines} ακόμα γραμμές")
    for w in _warnings(cfg):
        print(f"\nΠΡΟΣΟΧΗ: {w}")
    if errors:
        print(f"\nΒΡΕΘΗΚΑΝ {len(errors)} ΠΡΟΒΛΗΜΑΤΑ (δεν πρέπει να τρέξει):")
        for e in errors:
            print(" - " + e)
        return False
    print("\nOK: τα δεδομένα είναι έγκυρα.")
    if live:
        check_live(cfg, records or raw_records)
    return True


def template(steps_file, out=None, xlsx=False):
    """Φτιάχνει άδειο CSV ή Excel (κεφαλίδα + γραμμή-παράδειγμα) από τα parameters, για συμπλήρωση.
    Στο Excel οι στήλες κειμένου έχουν μορφή «Κείμενο», ώστε να μη χάνονται μηδενικά (π.χ. 007)."""
    with open(steps_file, encoding="utf-8") as f:
        cfg = yaml.safe_load(f)
    defs = _param_defs(cfg)
    cols = list(defs)
    gb = cfg.get("group_by")
    if gb and gb not in cols:
        cols.insert(0, gb)

    def sample(c):
        if c not in defs:
            return "1"                                  # στήλη group_by: αριθμός καταχώρησης
        spec = defs[c]
        if spec.get("example") not in (None, ""):
            return str(spec["example"])
        d = str(spec.get("default") or "")
        return "" if d.lower() == "today" else d        # κενό = εφαρμόζεται η προεπιλογή
    example = [sample(c) for c in cols]
    out = out or ("data_template.xlsx" if xlsx else "data_template.csv")
    if xlsx:
        import openpyxl
        from openpyxl.styles import Font
        from openpyxl.utils import get_column_letter
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Δεδομένα"
        ws.append(cols)
        ws.append(example)
        for c, name in enumerate(cols, start=1):
            ws.cell(1, c).font = Font(bold=True)
            ws.column_dimensions[get_column_letter(c)].width = max(12, len(name) + 4)
            if (defs.get(name) or {}).get("type", "text") in ("text", "choice"):
                for r in range(2, 501):
                    ws.cell(r, c).number_format = "@"
        ws.freeze_panes = "A2"
        wb.save(out)
    else:
        with open(out, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(cols)
            w.writerow(example)
    print(f"-> {out}: στήλες {', '.join(cols)}")


# ============================================================================ Φάκελος εκτέλεσης, συνέχεια
RESULT_HEADER = ["Εγγραφή", "Αποτέλεσμα", "Γραμμές", "Βήμα", "Μήνυμα", "Ώρα", "Διάρκεια (δευτ.)",
                 "Επαλήθευση", "Αποθήκευση", "Προσπάθειες", "Αποτύπωμα"]
STATUS_COLORS = {"OK": "#1a7f37", "ΣΦΑΛΜΑ": "#cf222e", "ΚΡΙΣΙΜΟ": "#82071e", "ΔΙΑΚΟΠΗ": "#bc4c00",
                 "ΠΑΡΑΛΕΙΨΗ": "#6e7781", "ΕΛΕΓΧΟΣ": "#9a6700"}


def _sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 16), b""):
            h.update(chunk)
    return h.hexdigest()


def _fingerprints(records):
    """Αποτύπωμα κάθε εγγραφής από τα ΑΡΧΙΚΑ δεδομένα (πριν από προεπιλογές όπως «σήμερα»), ώστε το
    --resume να αναγνωρίζει την ίδια εγγραφή και άλλη μέρα. Ίδιες εγγραφές παίρνουν #2, #3…"""
    seen, out = {}, []
    for lines in records:
        raw = json.dumps([sorted((str(k), str(v if v is not None else "").strip()) for k, v in ln.items())
                          for ln in lines], ensure_ascii=False)
        h = hashlib.sha256(raw.encode("utf-8")).hexdigest()[:12]
        seen[h] = seen.get(h, 0) + 1
        out.append(h if seen[h] == 1 else f"{h}#{seen[h]}")
    return out


def _new_run_dir(steps_file):
    stem = re.sub(r"[^\w.-]+", "_", os.path.splitext(os.path.basename(steps_file))[0])
    base = os.path.join("runs", f"{datetime.datetime.now():%Y%m%d_%H%M%S}_{stem}")
    path, n = base, 1
    while os.path.exists(path):
        n += 1
        path = f"{base}_{n}"
    os.makedirs(os.path.join(path, "inputs"))
    return path


def _read_results(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f, delimiter=";"))


def _previous_results(steps_file, exclude=None):
    """Τι έγινε σε προηγούμενες εκτελέσεις του ίδιου αρχείου βημάτων (runs/*), ανά αποτύπωμα
    εγγραφής. Ένα OK μένει OK για πάντα. Επιστρέφει ({αποτύπωμα: {...}}, [φάκελοι])."""
    name = os.path.basename(steps_file)
    known, runs = {}, []
    for d in sorted(glob.glob(os.path.join("runs", "*"))):
        if exclude and os.path.normpath(d) == os.path.normpath(exclude):
            continue
        try:
            with open(os.path.join(d, "run_info.json"), encoding="utf-8") as f:
                info = json.load(f)
            if (info.get("steps") or {}).get("name") != name:
                continue
            rows = _read_results(os.path.join(d, "results.csv"))
        except Exception:
            continue
        runs.append(d)
        for r in rows:
            fp, st = r.get("Αποτύπωμα"), r.get("Αποτέλεσμα")
            if not fp or st in ("ΠΑΡΑΛΕΙΨΗ", "ΕΛΕΓΧΟΣ"):
                continue
            if (known.get(fp) or {}).get("status") == "OK":
                continue
            known[fp] = {"status": st, "saved": r.get("Αποθήκευση", ""), "run": os.path.basename(d),
                         "no": r.get("Εγγραφή", "")}
    return known, runs


def _resume_decision(prev):
    """--resume: (κατάσταση, μήνυμα) αν η εγγραφή ΔΕΝ πρέπει να ξανατρέξει, αλλιώς None."""
    if prev is None:
        return None
    if prev["status"] == "OK":
        return "ΠΑΡΑΛΕΙΨΗ", f"Ήδη καταχωρήθηκε: OK στην εκτέλεση {prev['run']} (εγγραφή {prev['no']})"
    if prev["saved"] == "όχι":
        return None                                    # απέτυχε πριν από την αποθήκευση: ξανατρέχει
    why = ("στο βήμα αποθήκευσης ή μετά" if prev["saved"] == "ναι"
           else "και δεν έχει οριστεί βήμα αποθήκευσης (saves: true)")
    return "ΕΛΕΓΧΟΣ", (f"Στην εκτέλεση {prev['run']} (εγγραφή {prev['no']}) απέτυχε ({prev['status']}) "
                       f"{why}: ελέγξτε στην εφαρμογή αν καταχωρήθηκε. Αν όχι, διορθώστε τα δεδομένα "
                       "(τότε ξανατρέχει) ή τρέξτε την εγγραφή χωρίς --resume.")


def _run_record(bot, cfg, on_error, rec_no, lines, has_saves):
    """Μία εγγραφή, με ασφαλή επανάληψη: ξαναδοκιμάζει (έως RETRIES) μόνο αν απέτυχε ΠΡΙΝ από το
    βήμα αποθήκευσης και ο καθαρισμός (on_error) έκλεισε ό,τι άνοιξε."""
    row = lines[0]                                     # κεφαλίδα: τιμές από την 1η γραμμή
    bot.shots, bot.step_log, bot.cur_line = [], [], ""
    if bot.closed:                                     # η προηγούμενη εγγραφή έκλεισε την εφαρμογή (closes_app)
        try:
            bot.reopen()
        except Exception as e:
            bot.error_shot(rec_no)
            return {"status": "ΚΡΙΣΙΜΟ", "where": "άνοιγμα εφαρμογής", "message": str(e), "attempts": 0,
                    "stop": True, "saved": "", "secs": 0.0}
    try:
        start_handles = {w.handle for w in bot._top_windows()}
    except Exception:
        start_handles = set()
    earlier, attempt, stop, t0 = [], 0, False, time.time()
    while True:
        attempt += 1
        status, where, message = "OK", "", ""
        bot.saved = False if has_saves else None
        try:
            bot.win.set_focus()
            bot.reset_baseline()
            for n, step in enumerate(cfg["steps"], start=1):
                where = f"{n}. {_describe(step)}"
                bot.do(step, row, lines)
            where = "τέλος εγγραφής"
            if not bot.closed:                         # η εφαρμογή έκλεισε (closes_app): τίποτα να ελεγχθεί
                rest = bot.pending_until - time.time()     # ό,τι έμεινε από αναμονή που κόπηκε νωρίς
                bot.check_messages("τέλος εγγραφής", wait=max(0.0, rest), smart=False)
            where = ""
            message = " || ".join(f"{t} {b}".strip() for _, t, b in bot.recent)
        except StopRequested as e:
            status, message, stop = "ΔΙΑΚΟΠΗ", str(e), True
            bot.error_shot(rec_no)
        except FatalAppError as e:
            status, message, stop = "ΚΡΙΣΙΜΟ", str(e), True
            bot.error_shot(rec_no)
        except (AppError, LookupError, ValueError) as e:
            status, message = "ΣΦΑΛΜΑ", str(e)
            bot.error_shot(rec_no)
            try:
                bot.cleanup(on_error, row)
            except FatalAppError as e2:
                message, stop = f"{message} || {e2}", True
            except StopRequested as e2:
                status, message, stop = "ΔΙΑΚΟΠΗ", f"{message} || {e2}", True
            if not stop and not isinstance(e, ValueError) and bot.saved is False and attempt <= RETRIES:
                try:
                    left = [w for w in bot._top_windows() if w.handle not in start_handles]
                except Exception:
                    left = []
                if not left:
                    earlier.append(f"{attempt}η προσπάθεια: {where} {message}".strip())
                    log.warning("Εγγραφή %s: απέτυχε πριν από την αποθήκευση, ξαναδοκιμάζω (%s/%s)",
                                rec_no, attempt, RETRIES)
                    continue
                message += (f" || Δεν ξαναδοκίμασα: έμεινε ανοιχτό το «{left[0].window_text()}»"
                            " μετά τον καθαρισμό")
        break
    if earlier:
        message = " || ".join(([message] if message else []) + earlier)
    return {"status": status, "where": where, "message": message, "attempts": attempt, "stop": stop,
            "saved": {None: "", False: "όχι", True: "ναι"}[bot.saved],
            "secs": round(time.time() - t0, 1)}


def run(steps_file, data_file=None, limit=None, resume=False, step=False, sheet=None):
    """Εκτελεί τα βήματα μία φορά ανά εγγραφή. Όλα τα αρχεία της εκτέλεσης μπαίνουν σε νέο φάκελο
    runs/<ημερομηνία_ώρα>_<βήματα>: results.csv, report.html, robot_run.log, εικόνες σφαλμάτων και
    μηνυμάτων, αντίγραφα εισόδων (inputs/), run_info.json, SHA256SUMS.txt. Επιστρέφει τον φάκελο.
    resume: παραλείπει όσες εγγραφές καταχωρήθηκαν ήδη σε προηγούμενη εκτέλεση.
    step: βήμα-βήμα, με κόκκινο πλαίσιο και ερώτηση πριν από κάθε ενέργεια."""
    global OUT_DIR, STEP_MODE
    cfg, rows, records = _load(steps_file, data_file, sheet)
    for k, v in (cfg.get("settings") or {}).items():   # π.χ. settings: {pause: 0.5}
        if k.upper() not in SETTINGS:
            raise ValueError(f"Άγνωστη ρύθμιση «{k}». Επιτρέπονται: {', '.join(s.lower() for s in SETTINGS)}")
        globals()[k.upper()] = v
    fps = _fingerprints(records)                       # από τα αρχικά δεδομένα
    records, errors = validate(cfg, rows, records)     # πρώτα έλεγχος ΟΛΩΝ των δεδομένων
    if errors:
        raise DataError(errors)
    if limit:
        records, fps = records[:int(limit)], fps[:int(limit)]
    bot = Robot(cfg["app"], answers=cfg.get("answers"), error_words=cfg.get("error_words"),
                start=cfg.get("start"), no_verify=cfg.get("no_verify"), objects=cfg.get("_objects"),
                cleanup_answers=cfg.get("on_error_answers"))
    if START_CHECK:                                    # η εφαρμογή στην αρχική οθόνη, πριν από οτιδήποτε
        try:
            extra = bot._top_windows()
        except Exception:
            extra = []
        if extra:
            names = ", ".join(f"«{(w.window_text() or '').strip() or 'χωρίς τίτλο'}»" for w in extra[:5])
            raise NotReady(f"η εφαρμογή δεν είναι στην αρχική οθόνη: είναι ανοιχτό {names}. Κλείστε το "
                           "(π.χ. με «Ακύρωση», όχι «Αποθήκευση») και ξανατρέξτε. Αν είναι μόνιμο παράθυρο "
                           "της εφαρμογής, βάλτε στο YAML  settings: {start_check: false}.")
    on_error = cfg.get("on_error") or [{"keys": "{ESC}"}]
    columns = list(rows[0].keys()) if rows else []
    cap_cols = _capture_columns(cfg.get("steps"))
    has_saves = _has_saves(cfg["steps"])

    run_dir = _new_run_dir(steps_file)
    previous, prev_runs = _previous_results(steps_file, run_dir) if resume else ({}, [])
    inputs = [steps_file] + ([data_file] if data_file else []) + list(cfg.get("_object_files") or [])
    for f in inputs:
        shutil.copy2(f, os.path.join(run_dir, "inputs", os.path.basename(f)))
    info = {"tool": "Test Anything", "version": VERSION, "robot_sha256": _sha256(os.path.abspath(__file__)),
            "user": getpass.getuser(), "computer": platform.node(), "os": platform.platform(),
            "python": platform.python_version(), "app": cfg["app"],
            "started": datetime.datetime.now().isoformat(timespec="seconds"), "finished": None,
            "steps": {"name": os.path.basename(steps_file), "sha256": _sha256(steps_file)},
            "data": ({"name": os.path.basename(data_file), "sha256": _sha256(data_file),
                      "sheet": sheet or cfg.get("sheet")} if data_file else None),
            "objects": [{"name": os.path.basename(f), "sha256": _sha256(f)}
                        for f in cfg.get("_object_files") or []],
            "options": {"limit": limit, "resume": bool(resume), "step": bool(step)},
            "previous_runs": [os.path.basename(d) for d in prev_runs],
            "settings": {k.lower(): globals()[k] for k in SETTINGS}}
    handler = logging.FileHandler(os.path.join(run_dir, "robot_run.log"), encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    log.addHandler(handler)
    OUT_DIR, STEP_MODE = run_dir, bool(step)
    smart_configured = SMART_WAIT
    NOTES.clear()
    STOP.clear()
    _stop_reason[0] = ""
    watch = _StopWatch() if EMERGENCY_STOP else None
    if watch:
        watch.start()
        print(f"Έκτακτη διακοπή: {STOP_KEYS} ή το ποντίκι σε γωνία της οθόνης.")
    if resume:
        print(f"Συνέχεια (--resume): {len(prev_runs)} προηγούμενες εκτελέσεις του {os.path.basename(steps_file)}"
              + ("" if prev_runs else ": καμία, τρέχουν όλες οι εγγραφές"))
    report, results = [], os.path.join(run_dir, "results.csv")
    try:
        with open(results, "w", encoding="utf-8-sig", newline="") as out:
            res = csv.writer(out, delimiter=";")
            res.writerow(RESULT_HEADER + cap_cols + columns)
            for i, (lines, fp) in enumerate(zip(records, fps), start=1):
                row, prev = lines[0], previous.get(fp)
                decision = _resume_decision(prev) if resume else None
                if decision:
                    rec = {"status": decision[0], "where": "", "message": decision[1], "attempts": 0,
                           "stop": False, "saved": prev.get("saved", ""), "secs": 0, "checks": "",
                           "captures": {}, "shots": [], "steps": []}
                else:
                    if prev:
                        log.info("Εγγραφή %s: είχε αποτύχει πριν από την αποθήκευση (%s): ξανατρέχει",
                                 i, prev["run"])
                    rec = _run_record(bot, cfg, on_error, i, lines, has_saves)
                    rec.update(checks=_checks_text(bot), captures=dict(bot.captured),
                               shots=list(bot.shots), steps=list(bot.step_log))
                rec.update(no=i, lines=len(lines), fp=fp, data=row,
                           time=f"{datetime.datetime.now():%H:%M:%S}")
                res.writerow([i, rec["status"], len(lines), rec["where"], rec["message"], rec["time"],
                              rec["secs"], rec["checks"], rec["saved"], rec["attempts"], fp]
                             + [rec["captures"].get(c, "") for c in cap_cols]
                             + [row.get(c, "") for c in columns])
                out.flush()
                report.append(rec)
                log.info("Εγγραφή %s (%s γραμμές): %s %s %s", i, len(lines), rec["status"], rec["where"],
                         rec["message"])
                if rec["stop"]:
                    log.critical("Η εκτέλεση σταμάτησε: %s", rec["message"])
                    break
    finally:
        if watch:
            watch.halt.set()
        STEP_MODE = False
        globals()["SMART_WAIT"] = smart_configured
        STOP.clear()
        totals = {}
        for r in report:
            totals[r["status"]] = totals.get(r["status"], 0) + 1
        info.update(finished=datetime.datetime.now().isoformat(timespec="seconds"), totals=totals,
                    not_run=len(records) - len(report), notes=list(NOTES))
        log.removeHandler(handler)
        handler.close()
        try:
            _write_report(run_dir, info, report, cap_cols)
        except Exception as e:
            log.error("Δεν γράφτηκε το report.html: %s", e)
        if os.path.exists(results):
            info["results_sha256"] = _sha256(results)
        with open(os.path.join(run_dir, "run_info.json"), "w", encoding="utf-8") as f:
            json.dump(info, f, ensure_ascii=False, indent=1)
        _write_sums(run_dir)
        OUT_DIR = "."
    summary = ", ".join(f"{n} {s}" for s, n in totals.items()) or "καμία εγγραφή"
    if info["not_run"]:
        summary += f", {info['not_run']} δεν εκτελέστηκαν"
    print(f"\nΤέλος: {summary}.\nΦάκελος εκτέλεσης: {run_dir}\n"
          "  results.csv, report.html (ανοίγει στον browser), robot_run.log, εικόνες, SHA256SUMS.txt")
    for n in info["notes"]:
        print(f"ΣΗΜΕΙΩΣΗ: {n}")
    if NOTIFY:
        _notify("Test Anything: τέλος", f"{cfg['app']}: {summary}")
    return run_dir


def _write_sums(run_dir):
    """SHA256SUMS.txt: αποτύπωμα κάθε αρχείου της εκτέλεσης (όπως το sha256sum), για ακεραιότητα."""
    lines = []
    for root, _, files in os.walk(run_dir):
        for fn in files:
            p = os.path.join(root, fn)
            rel = os.path.relpath(p, run_dir).replace(os.sep, "/")
            if rel != "SHA256SUMS.txt":
                lines.append(f"{_sha256(p)}  {rel}")
    with open(os.path.join(run_dir, "SHA256SUMS.txt"), "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(sorted(lines, key=lambda x: x.split("  ", 1)[1])) + "\n")


def _write_report(run_dir, info, recs, cap_cols):
    """report.html: μία σελίδα (ανοίγει σε κάθε browser) με σύνοψη, κάθε εγγραφή, κάθε βήμα με χρόνο,
    επαληθεύσεις και τις εικόνες των σφαλμάτων ενσωματωμένες, όπως το log.html του Robot Framework."""
    def e(x):
        return html.escape("" if x is None else str(x))
    totals = info.get("totals") or {}
    try:
        dur = str(datetime.datetime.fromisoformat(info["finished"])
                  - datetime.datetime.fromisoformat(info["started"]))
    except Exception:
        dur = ""
    data = info.get("data") or {}
    meta = [("Εφαρμογή", info.get("app")),
            ("Βήματα", f"{info['steps']['name']}  (SHA-256 {info['steps']['sha256'][:16]}…)"),
            ("Δεδομένα", f"{data.get('name')}  (SHA-256 {str(data.get('sha256'))[:16]}…)"
             + (f", φύλλο {data['sheet']}" if data.get("sheet") else "") if data else "χωρίς αρχείο"),
            ("Χρήστης / υπολογιστής", f"{info.get('user')} / {info.get('computer')}"),
            ("Έναρξη / λήξη", f"{info.get('started')} / {info.get('finished')}  ({dur})"),
            ("Επιλογές", ", ".join(k for k, v in (info.get("options") or {}).items() if v) or "—"),
            ("Ρομπότ", f"Test Anything {info.get('version')}  (SHA-256 {info.get('robot_sha256', '')[:16]}…)")]
    badges = "".join(f'<span class="b" style="background:{STATUS_COLORS.get(k, "#555")}">{e(k)}: {n}</span>'
                     for k, n in totals.items())
    if info.get("not_run"):
        badges += f'<span class="b" style="background:#57606a">Δεν εκτελέστηκαν: {info["not_run"]}</span>'
    body = []
    for r in recs:
        color = STATUS_COLORS.get(r["status"], "#555")
        caps = "".join(f"<td>{e(r['captures'].get(c, ''))}</td>" for c in cap_cols)
        msg = (f"<b>{e(r['where'])}</b><br>" if r["where"] else "") + e(r["message"])
        body.append(f'<tr><td>{r["no"]}</td><td><span class="st" style="background:{color}">{e(r["status"])}'
                    f'</span></td><td>{r["lines"]}</td><td>{e(r.get("secs"))}</td><td>{e(r.get("checks"))}</td>'
                    f'{caps}<td class="msg">{msg}</td></tr>')
        det = []
        if r.get("data"):
            det.append("<h4>Δεδομένα (κεφαλίδα)</h4><table class='kv'>" + "".join(
                f"<tr><th>{e(k)}</th><td>{e(v)}</td></tr>" for k, v in r["data"].items()) + "</table>")
        if r.get("steps"):
            det.append("<h4>Βήματα</h4><table class='steps'><tr><th>Ώρα</th><th>Γραμμή</th><th>Βήμα</th>"
                       "<th>Δευτ.</th><th>Αποτέλεσμα</th></tr>" + "".join(
                           f"<tr class='{'' if str(o).startswith(('OK', 'προαιρ', 'παραλ')) else 'bad'}'>"
                           f"<td>{e(t)}</td><td>{e(ln)}</td><td>{e(d)}</td><td>{s}</td><td>{e(o)}</td></tr>"
                           for t, ln, d, s, o in r["steps"]) + "</table>")
        for shot in r.get("shots") or []:
            pth = os.path.join(run_dir, shot)
            if not os.path.exists(pth):
                continue
            if os.path.getsize(pth) < 4_000_000:
                with open(pth, "rb") as f:
                    b64 = base64.b64encode(f.read()).decode("ascii")
                det.append(f'<figure><img src="data:image/png;base64,{b64}" alt="{e(shot)}">'
                           f'<figcaption>{e(shot)}</figcaption></figure>')
            else:
                det.append(f'<p><a href="{e(shot)}">{e(shot)}</a></p>')
        if det:
            body.append(f'<tr class="det"><td></td><td colspan="{5 + len(cap_cols)}"><details>'
                        f'<summary>Λεπτομέρειες: βήματα, δεδομένα, εικόνες</summary>{"".join(det)}'
                        f'</details></td></tr>')
    cap_th = "".join(f"<th>{e(c)}</th>" for c in cap_cols)
    page = f"""<!DOCTYPE html>
<html lang="el"><head><meta charset="utf-8"><title>Test Anything: {e(info.get('app'))} ({e(info.get('started'))})</title>
<style>
body{{font-family:"Segoe UI",Arial,sans-serif;margin:24px;color:#1f2328;background:#fff}}
h1{{font-size:22px;margin:0 0 4px}} h4{{margin:14px 0 6px}}
table{{border-collapse:collapse;font-size:13px}} td,th{{border:1px solid #d0d7de;padding:5px 8px;vertical-align:top;text-align:left}}
th{{background:#f6f8fa}} .meta th{{width:190px}} .res{{width:100%;margin-top:14px}}
.b,.st{{display:inline-block;color:#fff;border-radius:12px;padding:2px 10px;margin:2px 6px 2px 0;font-weight:600;font-size:12px}}
.msg{{max-width:640px;word-break:break-word}} tr.bad td{{background:#fff1f0}} .det>td{{background:#fafbfc}}
details summary{{cursor:pointer;color:#0969da}} img{{max-width:100%;border:1px solid #d0d7de;margin-top:6px}}
figcaption{{font-size:11px;color:#57606a}} .note{{color:#57606a;font-size:12px}}
.warn{{background:#fff8c5;border:1px solid #d4a72c;padding:6px 10px;border-radius:6px}}
</style></head><body>
<h1>Test Anything: αναφορά εκτέλεσης</h1>
<p class="note">Οι εικόνες είναι μόνο τεκμήρια: το ρομπότ δεν τις διαβάζει. Αποτυπώματα SHA-256 όλων των αρχείων: SHA256SUMS.txt</p>
<table class="meta">{"".join(f"<tr><th>{e(k)}</th><td>{e(v)}</td></tr>" for k, v in meta)}</table>
<p>{badges}</p>
{"".join(f'<p class="warn">{e(n)}</p>' for n in info.get("notes") or [])}
<table class="res"><tr><th>#</th><th>Αποτέλεσμα</th><th>Γραμμές</th><th>Δευτ.</th><th>Επαλήθευση</th>{cap_th}<th>Βήμα / μήνυμα</th></tr>
{"".join(body)}
</table></body></html>
"""
    with open(os.path.join(run_dir, "report.html"), "w", encoding="utf-8") as f:
        f.write(page)


# ============================================================================ Έλεγχος στην οθόνη, «δείξε μου»
def _walk_steps(steps, row, line):
    """(αριθμός, βήμα, τιμές) για όλα τα βήματα· τα βήματα γραμμής με τις τιμές της 1ης γραμμής."""
    for n, st in enumerate(steps or [], start=1):
        if isinstance(st, dict) and isinstance(st.get("for_each_line"), list):
            for k, inner in enumerate(st["for_each_line"], start=1):
                yield f"{n}.{k}", inner, {**row, **line, "#": "1"}
        else:
            yield str(n), st, row


def _fmt_target(t):
    return json.dumps(t) if isinstance(t, (list, tuple)) else _q(t)


CONTAINER_TYPES = ("Group", "Pane", "Tab", "TabItem", "Table", "DataGrid", "List", "Tree", "Custom", "ToolBar")


def _container_of(el, group):
    """Η μικρότερη ομάδα με όνομα (Group, Tab, Table...) μέσα στην οποία βρίσκεται το στοιχείο."""
    best = None
    for c in group:
        if c is el or _ctype(c) not in CONTAINER_TYPES or not _name(c).strip() or _LOC_START.match(_name(c)):
            continue
        try:
            inside = [k for k in c.descendants() if k.is_visible()]
        except Exception:
            continue
        if any(_same_el(k, el) for k in inside):
            r = c.rectangle()
            area = (r.right - r.left) * (r.bottom - r.top)
            if best is None or area < best[0]:
                best = (area, c, inside)
    return (best[1], best[2]) if best else (None, [])


def suggest_locator(bot, el, kind=None):
    """Ο απλούστερος ΜΟΝΑΔΙΚΟΣ τρόπος να γραφτεί στο YAML αυτό το στοιχείο: όνομα, ετικέτα, id ή
    εντοπιστής. Κάθε υποψήφιος ελέγχεται στην οθόνη: πρέπει να βρίσκει αυτό το στοιχείο και μόνο
    αυτό (όχι «το πρώτο από δύο ίδια»). Προτιμώνται εντοπιστές που δεν εξαρτώνται από τον τίτλο του
    παραθύρου, γιατί σε πολλές εφαρμογές ο τίτλος συχνά αλλάζει (π.χ. «Παραγγελία 5001»)."""
    t, aid = _ctype(el), _aid(el)
    kind = kind or ("field" if t in FIELD_TYPES else "el")
    n = _name(el).replace("&", "").strip()
    w, group = bot._window_of(el)
    wt = _name(w).strip() if w is not None else ""
    cands = []
    if n and not _LOC_START.match(n) and not n.startswith("@"):
        cands.append(n)
    if kind == "field":
        lab = _label_of(el, group)
        if lab and lab not in cands:
            cands.append(lab)
    if aid:
        cands.append(f"id:{aid}")
    if n and t:
        cands.append(f"type:{t} and name:{n}")
    if t:
        box, inside = _container_of(el, group)
        if box is not None:
            same = _reading_order([e for e in inside if _ctype(e) == t
                                   and (not n or _norm_label(_name(e)) == _norm_label(n))])
            k = next((i for i, x in enumerate(same, start=1) if _same_el(x, el)), None)
            if k:
                what = f"type:{t}" + (f" and name:{n}" if n else "")
                cands.append(f"name:{_name(box).strip()} > {what}")
                cands.append(f"name:{_name(box).strip()} > {what} and index:{k}")
    if n and t and wt:
        cands.append(f"window:{wt} and type:{t} and name:{n}")
    if t:
        same = _reading_order([e for e in group if _ctype(e) == t
                               and (not n or _norm_label(_name(e)) == _norm_label(n))])
        k = next((i for i, x in enumerate(same, start=1) if _same_el(x, el)), None)
        if k:
            cands.append((f"window:{wt} and " if wt else "") + f"type:{t}"
                         + (f" and name:{n}" if n else "") + f" and index:{k}")
    fallback = None
    for c in cands:
        try:
            got = bot._locate_field(c) if kind == "field" else bot._locate(c)
            if not _same_el(got, el):
                continue
            hits = bot._field_candidates(c) if kind == "field" else bot._candidates(c)
        except ValueError:
            continue
        if len(hits) <= 1:
            return c
        fallback = fallback or c                 # βρίσκει το σωστό, αλλά ως «πρώτο από πολλά»
    if fallback is not None:
        return fallback
    r, wr = el.rectangle(), bot.w.rectangle()
    return [(r.left + r.right) // 2 - wr.left, (r.top + r.bottom) // 2 - wr.top]


def _live_verdict(bot, target, kind, optional=False):
    """(κείμενο, κατηγορία) για ένα στοιχείο ενός βήματος, χωρίς να το πατήσει."""
    later = "ΔΕΝ ΦΑΙΝΕΤΑΙ ΤΩΡΑ (συνήθως εμφανίζεται μετά από προηγούμενο βήμα)"
    if optional:
        later += ", προαιρετικό βήμα"
    if isinstance(target, (list, tuple)):
        return "θέση [x, y]: δεν ελέγχεται", "ok"
    if kind == "wait":
        if (any(_norm_label(target) in _norm_label(_name(w)) for w in bot.windows())
                or bot._locate(target) is not None):
            return "OK: υπάρχει ήδη", "ok"
        return "ΔΕΝ ΦΑΙΝΕΤΑΙ ΤΩΡΑ (το βήμα θα το περιμένει)", "missing"
    if kind == "value":
        try:
            v = bot.read_label(target, timeout=0)
        except LookupError:
            return later, "missing"
        return f"OK: δείχνει «{v.strip()[:40]}»", "ok"
    hits = bot._field_candidates(target) if kind == "field" else bot._candidates(target)
    if not hits:
        return later, "missing"
    chosen = bot._locate_field(target) if kind == "field" else bot._locate(target)
    if len(hits) > 1:
        wr = bot.w.rectangle()
        alts = []
        for h in _reading_order(hits)[:4]:
            r = h.rectangle()
            mark = "  <- θα χρησιμοποιηθεί" if _same_el(h, chosen) else ""
            alts.append(f"[{r.left - wr.left}, {r.top - wr.top}] {_fmt_target(suggest_locator(bot, h, kind))}{mark}")
        return (f"ΔΙΠΛΟ: {len(hits)} στοιχεία ταιριάζουν. Για ακρίβεια γράψτε στο βήμα έναν από αυτούς:\n"
                "        " + "\n        ".join(alts)), "dup"
    if chosen is not None and not _enabled(chosen):
        return "ΑΝΕΝΕΡΓΟ ΤΩΡΑ (συνήθως ενεργοποιείται από προηγούμενο βήμα)", "disabled"
    return f"OK ({_ctype(chosen) or 'στοιχείο'})", "ok"


def check_live(cfg, records):
    """check --live: με ανοιχτή την εφαρμογή, ψάχνει τα στοιχεία που χρησιμοποιούν τα βήματα ΧΩΡΙΣ
    κλικ και ΧΩΡΙΣ πληκτρολόγηση (όπως το --dryrun του Robot Framework, αλλά στην οθόνη). Βρίσκει
    διπλά ονόματα και προτείνει ακριβείς εντοπιστές. Επιστρέφει πλήθη ανά κατηγορία."""
    bot = Robot(cfg["app"], objects=cfg.get("_objects"))
    bot.reset_baseline()
    lines = records[0] if records else [{}]
    row = lines[0]
    print(f"\nΈλεγχος στην ανοιχτή εφαρμογή «{_name(bot.w)}» (χωρίς κλικ και πληκτρολόγηση, "
          "με τις τιμές της 1ης εγγραφής):")
    counts = {"ok": 0, "missing": 0, "dup": 0, "disabled": 0}
    for where, step, values in _walk_steps(cfg.get("steps"), row, lines[0]):
        action, arg, opts = _split_step(step)
        try:
            arg = _subst(arg, values)
        except AppError as ex:
            print(f"  {where}. {action}: {ex}")
            continue
        if action in ("click", "right_click", "double_click"):
            todo = [(arg, "el")]
        elif action == "fill":
            todo = [(k, "field") for k in arg]
        elif action == "capture":
            todo = [(v, "value") for v in arg.values()]
        elif action == "expect_value":
            todo = [(k, "value") for k in arg]
        elif action == "scroll_to":
            todo = [(k, "el") for k in arg]
        elif action == "wait_for":
            todo = [(arg, "wait")]
        else:
            continue
        for shown, kind in todo:
            try:
                target = bot._obj(shown)
            except ValueError as ex:
                print(f"  {where}. {action}: {ex}")
                continue
            verdict, cat = _live_verdict(bot, target, kind, bool(opts.get("optional")))
            counts[cat] += 1
            via = f" = {_fmt_target(target)}" if target != shown else ""
            print(f"  {where}. {action} {_fmt_target(shown)}{via}: {verdict}")
    print(f"\nΣύνοψη: {counts['ok']} βρέθηκαν, {counts['missing']} δεν φαίνονται τώρα (συνήθως "
          f"εμφανίζονται μετά από προηγούμενα βήματα), {counts['dup']} διπλά, {counts['disabled']} ανενεργά.")
    return counts


def _clickable(el):
    """Από κείμενο/εικόνα μέσα σε κουμπί, στο ίδιο το κουμπί (αυτό που πατάει ο χρήστης)."""
    try:
        if _ctype(el) in ("Text", "Image") and not _aid(el):
            p = el.parent()
            if p is not None and _ctype(p) in CLICKABLE and _name(p).strip():
                return p
    except Exception:
        pass
    return el


def _hover_line(bot, el):
    t, n, aid = _ctype(el), _name(el), _aid(el)
    kind = "field" if t in FIELD_TYPES else "el"
    sug = suggest_locator(bot, el, kind)
    use = (f'fill: {{{_q(sug)}: "..."}}' if kind == "field" and isinstance(sug, str)
           else f"click: {_fmt_target(sug)}")
    state = "" if _enabled(el) else "  (ανενεργό τώρα)"
    return f"{t or '?'} «{n}»{' id=' + aid if aid else ''}{state}\n    στο YAML:  {use}"


def hover(title, seconds=None):
    """«Δείξε μου» (inspect --hover, όπως το indicate του OpenRPA/UiPath): ό,τι δείχνει το ποντίκι
    στην εφαρμογή πλαισιώνεται με κόκκινο και γράφεται πώς θα το βρει το ρομπότ (επαληθευμένο).
    Τέλος με Ctrl+Shift+F12 ή Ctrl+C. Γράφει και hover.txt."""
    bot = Robot(title)
    print(f"Περάστε το ποντίκι πάνω από στοιχεία του «{_name(bot.w)}». Κάθε στοιχείο πλαισιώνεται "
          f"με κόκκινο και γράφεται πώς μπαίνει στο YAML. Τέλος: {STOP_KEYS} ή Ctrl+C.", flush=True)
    STOP.clear()
    watch = _StopWatch(corners=False)
    watch.start()
    last, shown, err = None, [], ""
    end = time.time() + seconds if seconds else None
    try:
        while not STOP.is_set() and (end is None or time.time() < end):
            try:
                x, y = win32api.GetCursorPos()
                if _pid_of(win32gui.GetAncestor(win32gui.WindowFromPoint((x, y)), 2)) == bot.pid:
                    el = _clickable(Desktop(backend="uia").from_point(x, y))
                    key = (_ctype(el), _name(el), _rect_key(el)) if el is not None else None
                    if el is not None and key != last:
                        last = key
                        _highlight(el)
                        line = _hover_line(bot, el)
                        print(line, flush=True)
                        shown.append(line)
            except Exception as ex:
                err = str(ex)
            time.sleep(0.3)
    except KeyboardInterrupt:
        pass
    finally:
        watch.halt.set()
        STOP.clear()
    with open("hover.txt", "w", encoding="utf-8") as f:
        f.write("\n".join(shown) + "\n")
    print(f"\n-> {len(shown)} στοιχεία στο hover.txt" + (f" (τελευταίο πρόβλημα: {err})" if err and not shown else ""))
    return shown


# ============================================================================ Καταγραφή (record)
STOP_HINT = "Ctrl+Shift+F12"
CLICK_BY_NAME_SKIP = {"Pane", "Window", "Custom", "Document", "Group", "Image", "Text", ""}
QUESTION_BUTTONS = ("ναι", "yes", "οχι", "no")
SAVE_WORDS = r"αποθηκευ|καταχωρ|οριστικοπ|\bsave\b|submit|\bpost\b"   # κουμπιά που μάλλον αποθηκεύουν


class _Snap:
    """Στιγμιότυπο στοιχείου (είδος, όνομα, θέση) για γρήγορη αναζήτηση ετικετών."""
    def __init__(self, e):
        self.ctype, self.name, self.aid, self.r = _ctype(e), _name(e), _aid(e), e.rectangle()

    def rectangle(self):
        return self.r


def _label_from_snapshot(snaps, rect):
    """Η ετικέτα (Text) που αντιστοιχεί σε πεδίο με θέση rect, από το στιγμιότυπο."""
    key = (rect.left, rect.top, rect.right, rect.bottom)
    fields = [s for s in snaps if s.ctype in FIELD_TYPES]
    best = None
    for t in snaps:
        if t.ctype != "Text" or not t.name.strip():
            continue
        f = _nearest_field(t.r, fields)
        if f is not None and (f.r.left, f.r.top, f.r.right, f.r.bottom) == key:
            d = abs(rect.left - t.r.right) + abs(rect.top - t.r.top)
            if best is None or d < best[0]:
                best = (d, t.name.strip().rstrip(":").strip())
    return best[1] if best else ""


def _snap_at(snaps, x, y):
    """Το μικρότερο στοιχείο με όνομα που περιέχει το σημείο (x, y), από στιγμιότυπο.
    Χρειάζεται για μενού και λίστες που κλείνουν αμέσως μετά το κλικ."""
    hits = [sn for sn in snaps if sn.name.strip() and sn.ctype not in CLICK_BY_NAME_SKIP
            and sn.r.left <= x < sn.r.right and sn.r.top <= y < sn.r.bottom]
    if not hits:
        return None
    return min(hits, key=lambda sn: (sn.r.right - sn.r.left) * (sn.r.bottom - sn.r.top))


def _elem_info(bot, e, snaps):
    r, wr = e.rectangle(), bot.w.rectangle()
    info = {"name": _name(e), "control_type": _ctype(e), "automation_id": _aid(e),
            "rect": [r.left - wr.left, r.top - wr.top, r.right - wr.left, r.bottom - wr.top]}
    if info["control_type"] in FIELD_TYPES:
        info["label"] = info["name"] or _label_from_snapshot(snaps, r)
    return info


def _focused():
    """Το στοιχείο που έχει το focus (UI Automation) και αν είναι πεδίο κωδικού."""
    from pywinauto.controls.uiawrapper import UIAWrapper
    from pywinauto.uia_defines import IUIA
    from pywinauto.uia_element_info import UIAElementInfo
    raw = IUIA().iuia.GetFocusedElement()
    try:
        pwd = bool(raw.CurrentIsPassword)
    except Exception:
        pwd = False
    return UIAWrapper(UIAElementInfo(raw)), pwd


def record(title, out="recording.json"):
    """Καταγράφει κλικ, πληκτρολόγηση, ροδέλα και μηνύματα ΜΟΝΟ στην εφαρμογή-στόχο, μέχρι
    Ctrl+Shift+F12. Γράφει recording.json (όλα τα συμβάντα) και recording_draft.yaml (πρόχειρο).
    Ό,τι γράφεται σε πεδίο κωδικού καταγράφεται ως ***."""
    import queue
    import threading

    import win32gui
    import win32process
    from pynput import keyboard as pkb
    from pynput import mouse as pms

    bot = Robot(title)
    bot.reset_baseline()
    seen = set(bot.baseline)
    q, stop, mods = queue.Queue(), threading.Event(), set()
    K = pkb.Key
    special = {K.tab: "{TAB}", K.enter: "{ENTER}", K.esc: "{ESC}", K.backspace: "{BACKSPACE}",
               K.delete: "{DELETE}", K.up: "{UP}", K.down: "{DOWN}", K.left: "{LEFT}",
               K.right: "{RIGHT}", K.home: "{HOME}", K.end: "{END}", K.page_up: "{PGUP}",
               K.page_down: "{PGDN}"}
    for n in range(1, 25):
        if hasattr(K, f"f{n}"):
            special[getattr(K, f"f{n}")] = f"{{F{n}}}"
    if hasattr(K, "insert"):
        special[K.insert] = "{INSERT}"
    ctrl = {K.ctrl, K.ctrl_l, K.ctrl_r}
    shift = {K.shift, K.shift_l, K.shift_r}
    alt = {K.alt, K.alt_l, K.alt_r} | ({K.alt_gr} if hasattr(K, "alt_gr") else set())

    def pid_of(hwnd):
        try:
            return win32process.GetWindowThreadProcessId(hwnd)[1]
        except Exception:
            return None

    def root_at(x, y):
        return win32gui.GetAncestor(win32gui.WindowFromPoint((x, y)), 2)   # 2 = GA_ROOT

    # Οι listeners μόνο βάζουν συμβάντα στην ουρά· η ανάγνωση στοιχείων γίνεται στο κύριο νήμα.
    def on_click(x, y, button, pressed):
        if stop.is_set():
            return False
        if pressed:
            root = root_at(x, y)
            if pid_of(root) == bot.pid:
                q.put(("click", x, y, root, str(button), time.time()))

    def on_scroll(x, y, dx, dy):
        if stop.is_set():
            return False
        if pid_of(root_at(x, y)) == bot.pid:
            q.put(("scroll", x, y, dy))

    def on_press(key):
        if stop.is_set():
            return False
        for group, name in ((ctrl, "ctrl"), (shift, "shift"), (alt, "alt")):
            if key in group:
                mods.add(name)
                return None
        if key == K.f12 and {"ctrl", "shift"} <= mods:
            stop.set()
            return False
        if pid_of(win32gui.GetForegroundWindow()) != bot.pid:
            return None
        prefix = ("^" if "ctrl" in mods else "") + ("%" if "alt" in mods else "")
        if key in special:
            q.put(("key", prefix + ("+" if "shift" in mods else "") + special[key]))
        elif key == K.space and not prefix:
            q.put(("char", " "))
        else:
            vk, ch = getattr(key, "vk", None), getattr(key, "char", None)
            if prefix:
                if vk and (0x30 <= vk <= 0x39 or 0x41 <= vk <= 0x5A):
                    q.put(("key", prefix + chr(vk).lower()))
            elif ch and ch.isprintable():
                q.put(("char", ch))
        return None

    def on_release(key):
        for group, name in ((ctrl, "ctrl"), (shift, "shift"), (alt, "alt")):
            if key in group:
                mods.discard(name)

    events, buf, buf_field = [], [], None
    last_snap, idle_since, t0 = time.time(), 0.0, time.time()
    wkinds = {bot.main_handle: "main"}      # παράθυρο -> main / menu / form / message
    # Στιγμιότυπο κάθε παραθύρου (όνομα, είδος, θέση στοιχείων): από αυτό διαβάζεται το κλικ όταν
    # το παράθυρο κλείσει ή αλλάξει πριν προλάβουμε να το δούμε ζωντανά (μενού, κουμπί διαλόγου).
    win_snaps = {}

    def snap_window(handle, w):
        try:
            win_snaps[handle] = [_Snap(e) for e in w.descendants() if e.is_visible()]
        except Exception:
            pass

    def all_snaps():
        return [sn for v in win_snaps.values() for sn in v]

    snap_window(bot.main_handle, bot.w)

    def add(ev):
        ev["t"] = round(time.time() - t0, 2)
        events.append(ev)

    def save():
        with open(out, "w", encoding="utf-8") as f:
            json.dump({"app": title, "window": _name(bot.w),
                       "recorded": datetime.datetime.now().isoformat(timespec="seconds"),
                       "events": events}, f, ensure_ascii=False, indent=1)

    def flush():
        nonlocal buf, buf_field
        if buf:
            pwd = bool(buf_field and buf_field.get("password"))
            add({"type": "text", "text": "***" if pwd else "".join(buf), "field": buf_field})
        buf, buf_field = [], None

    print(f"Καταγραφή στο «{_name(bot.w)}». Κάντε την εργασία ΜΙΑ φορά με το χέρι.\n"
          f"Στο τέλος πατήστε {STOP_HINT}.")
    ml = pms.Listener(on_click=on_click, on_scroll=on_scroll)
    kl = pkb.Listener(on_press=on_press, on_release=on_release)
    ml.start()
    kl.start()
    def handle(item):
        """Ένα συμβάν από την ουρά -> εγγραφή στη λίστα events."""
        nonlocal buf_field
        kind = item[0]
        if kind == "char":
            if not buf:                                 # αρχή κειμένου: σε ποιο πεδίο γράφει;
                try:
                    fe, pwd = _focused()
                    buf_field = {**_elem_info(bot, fe, all_snaps()), "password": pwd}
                except Exception as ex:
                    buf_field = {"error": str(ex)}
                try:
                    buf_field["hwnd"] = win32gui.GetForegroundWindow()
                except Exception:
                    pass
            buf.append(item[1])
            return
        if kind == "key" and item[1] == "{BACKSPACE}" and buf:
            buf.pop()
            return
        flush()
        wr = bot.w.rectangle()
        if kind == "key":
            add({"type": "key", "keys": item[1]})
        elif kind == "scroll":
            add({"type": "scroll", "x": item[1] - wr.left, "y": item[2] - wr.top,
                 "steps": int(item[3])})
        else:
            _, x, y, root, button, t_press = item
            if root not in wkinds:
                check_popups()                  # το παράθυρο άνοιξε μόλις τώρα: πρώτα τι είναι
            wkind = wkinds.get(root, "unknown")   # unknown: έκλεισε πριν το δούμε (μενού/λίστα)
            ev = {"type": "click", "button": button, "window": wkind, "hwnd": root,
                  "in_popup": wkind == "message", "x": x - wr.left, "y": y - wr.top}
            live = None
            if wkind not in ("menu", "unknown"):
                try:
                    live = Desktop(backend="uia").from_point(x, y)
                except Exception as ex:
                    ev["error"] = str(ex)
                if root_at(x, y) != root:       # το παράθυρο έκλεισε/καλύφθηκε: όχι ζωντανή ανάγνωση
                    live = None
            if live is not None:
                ev.update(_elem_info(bot, live, all_snaps()))
            else:
                sn = _snap_at(win_snaps.get(root, []), x, y)
                if sn is not None:
                    ev.update({"name": sn.name, "control_type": sn.ctype, "automation_id": sn.aid})
                elif wkind != "unknown":
                    ev["window"] = "unknown"
            add(ev)
            ev["t"] = round(t_press - t0, 2)

    def check_popups():
        for hw in bot._top_windows():          # νέα παράθυρα: μήνυμα, μενού ή φόρμα;
            if hw.handle in seen:
                continue
            seen.add(hw.handle)
            bot._settle(hw)
            t_, body, buttons = bot._read_popup(hw)
            kind = bot.window_kind(hw)
            if re.search(FATAL_WORDS, _norm(f"{t_} {body}")):
                kind = "message"
            wkinds[hw.handle] = kind
            try:
                snap_window(hw.handle, Desktop(backend="uia").window(handle=hw.handle)
                            .wrapper_object())
            except Exception:
                pass
            flush()
            if kind == "message":
                add({"type": "popup", "title": t_, "text": body,
                     "buttons": [_name(b) for b in buttons]})
            else:
                add({"type": "window", "kind": kind, "title": t_, "hwnd": hw.handle})

    saved_count, last_save = 0, time.time()
    try:
        while not stop.is_set():
            if len(events) != saved_count and time.time() - last_save > 5:
                save()                                      # ενδιάμεση αποθήκευση κάθε λίγα δευτ.
                saved_count, last_save = len(events), time.time()
            try:
                item = q.get(timeout=0.3)
                idle_since = time.time()
            except queue.Empty:
                item = None
            if item is not None:
                handle(item)            # πρώτα η ενέργεια του χρήστη, μετά το μήνυμα που προκάλεσε
            check_popups()
            if item is None and time.time() - idle_since > 1.5 and time.time() - last_snap > 5:
                snap_window(bot.main_handle, bot.w)         # ανανέωση όσο ο χρήστης δεν κάνει τίποτα
                for hw in bot._top_windows():
                    try:
                        snap_window(hw.handle, Desktop(backend="uia").window(handle=hw.handle)
                                    .wrapper_object())
                    except Exception:
                        pass
                last_snap = time.time()
    except KeyboardInterrupt:
        pass
    finally:
        stop.set()
        ml.stop()
        kl.stop()
    flush()
    save()
    draft_path = out.rsplit(".", 1)[0] + "_draft.yaml"
    with open(draft_path, "w", encoding="utf-8") as f:
        f.write(draft_yaml(title, events))
    print(f"\n{len(events)} συμβάντα -> {out}\nΠρόχειρο YAML -> {draft_path}")


def _q(s):
    """Κείμενο σε εισαγωγικά, έγκυρο ως YAML."""
    return json.dumps(str(s), ensure_ascii=False)


def _one_line(s):
    """Για σχόλια YAML: χωρίς αλλαγές γραμμής."""
    return " ".join(str(s or "").split())


def _step_start(lines):
    """Θέση της γραμμής όπου αρχίζει το τελευταίο βήμα του προχείρου («  - …»)."""
    for n in range(len(lines) - 1, -1, -1):
        if lines[n].startswith("  - "):
            return n
    return len(lines)


def draft_yaml(title, events):
    """Πρόχειρο steps YAML από τα συμβάντα της καταγραφής. Οι τιμές μένουν όπως γράφτηκαν·
    το Claude αποφασίζει μαζί με τον χρήστη ποιες γίνονται ${στήλες} και ποια βήματα
    επαναλαμβάνονται ανά γραμμή (for_each_line)."""
    lines, answers, fill, keys = [], [], [], []
    pending_popup = None
    new_form = None                 # φόρμα που μόλις άνοιξε: το 1ο βήμα μέσα της περιμένει να φορτώσει

    def wait_new_form(ev, what):
        """Πριν από το 1ο βήμα σε φόρμα που άνοιξε: wait_for (πολλές φόρμες αργούν να ανοίξουν)."""
        nonlocal new_form
        if new_form and ev.get("hwnd") == new_form["hwnd"]:
            title = _one_line(new_form.get("title"))
            if title or what:
                lines.append(f"  - wait_for: {_q(title or what)}   # waits for the window"
                             f"{' «' + title + '»' if title else ''} to open")
        new_form = None

    def flush_fill():
        if fill:
            lines.append("  - fill:")
            lines.extend(f"      {_q(lab)}: {_q(val)}" for lab, val in fill)
            fill.clear()

    def flush_keys():
        if keys:
            lines.append(f"  - keys: {_q(''.join(keys))}")
            keys.clear()

    def flush_all():
        flush_fill()
        flush_keys()

    def add_then(kind, title, why):
        """Έλεγχος αποτελέσματος στο βήμα που μόλις γράφτηκε, από αυτό που είδε η καταγραφή.
        False αν δεν υπάρχει βήμα να τον πάρει (ή έχει ήδη then)."""
        last = next((ln for ln in reversed(lines) if not ln.lstrip().startswith("#")), "")
        if not title or not last.startswith(("  - ", "    ", "      ")) or any(
                ln.startswith("    then:") for ln in lines[_step_start(lines):]):
            return False
        lines.append(f"    then: {{{kind}: {_q(title)}}}   # {why}")
        return True

    i = 0
    while i < len(events):
        ev, typ = events[i], events[i].get("type")
        nxt = events[i + 1] if i + 1 < len(events) else {}
        if (typ == "click" and nxt.get("type") == "click" and ev.get("window") != "message"
                and "left" in str(ev.get("button")) and "left" in str(nxt.get("button"))
                and abs(nxt.get("x", 0) - ev.get("x", 0)) <= 4
                and abs(nxt.get("y", 0) - ev.get("y", 0)) <= 4
                and 0 <= nxt.get("t", 0) - ev.get("t", 0) <= 0.5):
            ev, nxt = {**ev, "double": True}, (events[i + 2] if i + 2 < len(events) else {})
            i += 1                                        # διπλό κλικ: δύο γρήγορα κλικ στο ίδιο σημείο
        if typ == "window":
            if ev.get("kind") == "form":
                flush_all()
                title = _one_line(ev.get("title"))
                if add_then("window", title, "from the recording: this window opened"):
                    new_form = None                       # το then περιμένει ήδη να ανοίξει
                else:
                    lines.append(f"  # window opened: «{title}»")
                    new_form = ev
        elif typ == "window_closed":
            flush_all()
            title = _one_line(ev.get("title"))
            if not add_then("closed", title, "from the recording: this window closed"):
                lines.append(f"  # window closed: «{title}»")
        elif typ == "popup":
            flush_all()
            lines.append(f"  # message: «{_one_line(ev.get('title'))}» {_one_line(ev.get('text'))}"
                         f"  buttons: {_one_line(ev.get('buttons'))}")
            pending_popup = ev
        elif typ == "click" and ev.get("in_popup"):
            flush_all()
            btn = (ev.get("name") or "").replace("&", "")
            lines.append(f"  #   -> pressed: {_one_line(btn) or '?'}")
            if pending_popup and btn and any(
                    _norm_label(b) in QUESTION_BUTTONS for b in pending_popup.get("buttons", [])):
                answers.append((pending_popup.get("text") or pending_popup.get("title") or "", btn))
            pending_popup = None
        elif typ == "click":
            ct, name, label = ev.get("control_type", ""), ev.get("name", ""), ev.get("label", "")
            action = ("right_click" if "right" in str(ev.get("button"))
                      else "double_click" if ev.get("double") else "click")
            where = {"menu": "   # in the menu/list opened by the previous step"}.get(
                ev.get("window"), "")
            if ct in FIELD_TYPES and label and nxt.get("type") == "text" and action == "click":
                pass                                      # το fill που ακολουθεί κάνει και το κλικ
            elif ev.get("window") == "unknown":
                flush_all()
                lines.append(f"  - {action}: [{ev.get('x')}, {ev.get('y')}]   # in a menu/list that "
                             "closed before it could be read: check it, or write its name")
                new_form = None
            elif name.strip() and ct not in CLICK_BY_NAME_SKIP and ct not in FIELD_TYPES:
                flush_all()
                wait_new_form(ev, name.replace("&", ""))
                lines.append(f"  - {action}: {_q(name.replace('&', ''))}{where}")
                if action == "click" and re.search(SAVE_WORDS, _norm(name)):
                    lines.append("    saves: true   # save step (check it): no automatic retry "
                                 "after this point")
            else:
                flush_all()
                new_form = None
                note = _one_line(f"{ct} {name}") or "no name"
                lines.append(f"  - {action}: [{ev.get('x')}, {ev.get('y')}]   # {note}")
        elif typ == "text":
            fld = ev.get("field") or {}
            label = fld.get("label", "")
            if fld.get("password"):
                flush_all()
                lines.append('  - type: "${password}"   # password field: NEVER write the password here')
            elif label:
                flush_keys()
                if new_form:
                    flush_fill()
                    wait_new_form(fld, label)
                fill.append((label, ev.get("text", "")))
                if nxt.get("type") == "key" and nxt.get("keys") == "{TAB}":
                    i += 1                                # το fill πατάει ήδη Tab
            else:
                flush_all()
                lines.append(f"  - type: {_q(ev.get('text', ''))}")
        elif typ == "key":
            flush_fill()
            keys.append(ev.get("keys", ""))
        elif typ == "scroll":
            flush_all()
            total = ev.get("steps", 0)
            while i + 1 < len(events) and events[i + 1].get("type") == "scroll":
                i += 1
                total += events[i].get("steps", 0)
            lines.append(f"  - scroll: [{ev.get('x')}, {ev.get('y')}, {total}]"
                         "   # for a list of lines, prefer keys")
        elif typ == "scroll_to":
            flush_all()
            h, v = ev.get("h"), ev.get("v")
            val = json.dumps(v if h is None else [h, v])
            lines.append(f"  - scroll_to: {{{_q(ev.get('target', ''))}: {val}}}"
                         "   # exact scroll position (%) from the recording")
        i += 1
    flush_all()

    out = [f"# DRAFT from recording ({datetime.date.today():%d/%m/%Y}). "
           "Review it before running.", f"app: {_q(title)}"]
    if answers:
        out.append("answers:")
        out.extend(f"  {_q(text[:60])}: {_q(btn)}" for text, btn in answers)
    out.append("steps:")
    out.extend(lines if any(not ln.lstrip().startswith("#") for ln in lines) else lines + ["  []"])
    out += ["on_error:", '  - keys: "{ESC}"']
    return "\n".join(out) + "\n"


def _elements_lines(bot):
    """Παράθυρα και στοιχεία της εφαρμογής, μία γραμμή το καθένα: είδος | όνομα | id | θέση."""
    wr = bot.w.rectangle()
    lines = []
    for w, els in zip(bot.windows(), bot.elements_by_window()):
        lines.append(f"Παράθυρο: {_name(w)}")
        for e in els:
            r = e.rectangle()
            lines.append(f"{_ctype(e):<12} | {_name(e)[:60]:<60} | id={_aid(e):<20} | "
                         f"[{r.left - wr.left}, {r.top - wr.top}]")
        lines.append("")
    return lines


def inspect(title):
    """Γράφει στο elements.txt (και στην οθόνη) όλα τα στοιχεία του παραθύρου:
    είδος, όνομα, automation id, θέση. Από αυτό γράφονται τα βήματα, χωρίς screenshot."""
    lines = _elements_lines(Robot(title))
    with open("elements.txt", "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print("\n".join(lines))
    print("\n-> αποθηκεύτηκε στο elements.txt")


def where(title, seconds=5):
    bot = Robot(title)
    print(f"Βάλτε το ποντίκι στο σημείο... ({seconds} δευτ.)")
    time.sleep(seconds)
    x, y = win32api.GetCursorPos()
    wr = bot.w.rectangle()
    print(f"click: [{x - wr.left}, {y - wr.top}]")


def popups(title):
    bot = Robot(title)
    for hw in bot._top_windows():
        t, body, buttons = bot._read_popup(hw)
        kind, _ = bot._classify(t, body, buttons, bot.answers)
        wkind = bot.window_kind(hw)
        if kind != "ΚΡΙΣΙΜΟ" and wkind != "message":
            kind = {"menu": "ΜΕΝΟΥ/ΛΙΣΤΑ", "form": "ΠΑΡΑΘΥΡΟ ΕΡΓΑΣΙΑΣ"}[wkind] + ", όχι μήνυμα"
        print(f"[{kind}] τίτλος: {t!r}\n   κείμενο: {body!r}\n"
              f"   κουμπιά: {[_name(b) for b in buttons]}\n")


def _opt(args, name, has_value=False):
    """Αφαιρεί μια επιλογή (--resume, --sheet Χ…) από τα ορίσματα και επιστρέφει την τιμή της."""
    if name not in args:
        return None if has_value else False
    i = args.index(name)
    if not has_value:
        del args[i]
        return True
    if i + 1 >= len(args):
        raise SystemExit(f"Λείπει τιμή μετά το {name}")
    v = args[i + 1]
    del args[i:i + 2]
    return v


if __name__ == "__main__":
    argv = sys.argv[1:]
    if argv[:1] == ["selftest"]:
        runner = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                              "tests", "run_tests.py")
        import subprocess
        sys.exit(subprocess.call([sys.executable, runner] + argv[1:]))
    if len(argv) < 2:
        print(__doc__)
        sys.exit(0)
    cmd = argv.pop(0)

    def _no_unknown(args):
        bad = [a for a in args if a.startswith("--")]
        if bad:
            raise SystemExit(f"Άγνωστη επιλογή «{bad[0]}» για το {cmd}. Δείτε: python testanything.py")
    try:
        if cmd == "inspect":
            hov = _opt(argv, "--hover")
            _no_unknown(argv)
            hover(argv[0]) if hov else inspect(argv[0])
        elif cmd == "where":
            where(argv[0])
        elif cmd == "popups":
            popups(argv[0])
        elif cmd == "record":
            record(argv[0])
        elif cmd == "check":
            live, sheet = _opt(argv, "--live"), _opt(argv, "--sheet", True)
            _no_unknown(argv)
            sys.exit(0 if check(argv[0], argv[1] if len(argv) > 1 else None, live=live, sheet=sheet) else 2)
        elif cmd == "template":
            xl = _opt(argv, "--xlsx")
            _no_unknown(argv)
            template(argv[0], xlsx=xl)
        elif cmd == "run":
            lim, sheet = _opt(argv, "--limit", True), _opt(argv, "--sheet", True)
            resume, step = _opt(argv, "--resume"), _opt(argv, "--step")
            _no_unknown(argv)
            if lim is not None and not (lim.isdigit() and int(lim) > 0):
                raise SystemExit(f"Το --limit θέλει θετικό αριθμό, όχι «{lim}»")
            try:
                run(argv[0], argv[1] if len(argv) > 1 else None, limit=int(lim) if lim else None,
                    resume=resume, step=step, sheet=sheet)
            except DataError as e:
                print("ΔΕΝ ΕΤΡΕΞΕ: τα δεδομένα ή τα βήματα έχουν προβλήματα:")
                for err in e.errors:
                    print(" - " + err)
                sys.exit(2)
        else:
            print(__doc__)
    except FileNotFoundError as e:
        print(f"ΔΕΝ ΕΤΡΕΞΕ: δεν βρέθηκε το αρχείο «{e.filename}»")
        sys.exit(2)
    except (ValueError, LookupError, OSError, yaml.YAMLError) as e:   # λείπει αρχείο, κλειστή εφαρμογή…
        print(f"ΔΕΝ ΕΤΡΕΞΕ: {e}")
        sys.exit(2)
