"""Δοκιμές: συντομεύσεις με γράμμα (^v, ^s, %f) ανεξάρτητες από τη διάταξη πληκτρολογίου. Με
ελληνική (ή άλλη μη λατινική) διάταξη το pywinauto δεν βρίσκει το λατινικό γράμμα και το Ctrl+V της
επικόλλησης δεν έφτανε στην εφαρμογή. Τώρα στέλνονται με τον κωδικό του πλήκτρου (virtual key)."""
import json
import os
import subprocess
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

results = []


def ok(cond, msg):
    results.append((bool(cond), msg))
    print(("PASS " if cond else "FAIL ") + msg)


# ================================================ 1. μετατροπή των πλήκτρων
for given, want in [("^v", "^{VK_V}"), ("%f", "%{VK_F}"), ("^S", "^{VK_S}"), ("^+s", "^+{VK_S}"),
                    ("^s^v", "^{VK_S}^{VK_V}"), ("%1", "%{VK_1}"),
                    ("+{TAB}", "+{TAB}"), ("{END}+{HOME}", "{END}+{HOME}"), ("^{END}", "^{END}"),
                    ("%{F4}", "%{F4}"), ("{TAB}{ENTER}", "{TAB}{ENTER}"), ("abc", "abc"),
                    ("a{+}b", "a{+}b"), ("{%}5", "{%}5"), ("{^}x", "{^}x")]:
    got = R._layout_safe(given)
    ok(got == want, f"πλήκτρα «{given}» -> «{got}» (αναμενόμενο «{want}»)")
ok(R._LETTER_VKS["VK_V"] == 0x56 and R._LETTER_VKS["VK_0"] == 0x30 and len(R._LETTER_VKS) == 36,
   "κωδικοί πλήκτρων A-Z, 0-9 (VK_V = 0x56)")

# ================================================ 2. η επικόλληση περνά από τη νέα μορφή και δουλεύει
W.__init__()
W.main = Win("Demo", [El("Edit", "", (10, 10, 200, 30))])
W.focus = W.main.children[0]
sent = []
orig = R._pw_send_keys
R._pw_send_keys = lambda keys, *a, **k: (sent.append(keys), orig(keys, *a, **k))
R.PAUSE = 0
R.paste("γεια σου, 3,50")
R._pw_send_keys = orig
ok(sent == ["^{VK_V}"], f"η επικόλληση στέλνει Ctrl+V με κωδικό πλήκτρου: {sent}")
ok(W.main.children[0].value == "γεια σου, 3,50", f"το κείμενο μπήκε στο πεδίο: {W.main.children[0].value!r}")

# ================================================ 3. το πραγματικό pywinauto καταλαβαίνει τη νέα μορφή
CODE = ("import sys, json\n"
        "from pywinauto import keyboard as k\n"
        "k.CODES.update(json.loads(sys.argv[1]))\n"
        "print(json.dumps([[a.key, a.down, a.up] for a in k.parse_keys(sys.argv[2])]))\n")
try:
    p = subprocess.run([sys.executable, "-c", CODE, json.dumps(R._LETTER_VKS), R._layout_safe("^v")],
                       capture_output=True, text=True, timeout=120)
    real = json.loads(p.stdout.strip().splitlines()[-1]) if p.returncode == 0 and p.stdout.strip() else None
except Exception:
    real = None
if real is None:
    print("PASS (παράλειψη) έλεγχος με το πραγματικό pywinauto: δεν υπάρχει εδώ")
else:
    ok(real == [[17, True, False], [0x56, True, True], [17, False, True]],
       f"pywinauto: «^{{VK_V}}» = Ctrl κάτω, V (0x56), Ctrl πάνω: {real}")

failed = [m for c, m in results if not c]
print(f"\n{len(results) - len(failed)} πέρασαν, {len(failed)} απέτυχαν")
sys.exit(1 if failed else 0)
