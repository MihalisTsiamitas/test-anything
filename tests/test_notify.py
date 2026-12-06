"""Δοκιμή: ειδοποιήσεις των Windows του καταγραφέα (Home = έναρξη, End = τέλος), χωρίς οθόνη.

Ελέγχει ότι η ειδοποίηση φτιάχνεται σωστά (κρυφό powershell.exe, κείμενα ως μεταβλητές
περιβάλλοντος, χωρίς ήχο), ότι ένα σφάλμα της δεν σταματά την καταγραφή, και ότι βγαίνει στα
armed / started / End / time_limit. Η πραγματική εμφάνιση ελέγχεται με --live.
"""
import base64
import os
import sys
import tempfile
import threading
import types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "scripts"))
for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

results = []


def ok(cond, msg):
    results.append((bool(cond), msg))
    print(("PASS " if cond else "FAIL ") + msg)


def finish():
    failed = [m for c_, m in results if not c_]
    print(f"\n{len(results) - len(failed)} πέρασαν, {len(failed)} απέτυχαν")
    sys.exit(1 if failed else 0)


if sys.platform != "win32":
    ok(True, "ειδοποιήσεις: παράλειψη (όχι Windows)")
    finish()

import desktop_events as de  # noqa: E402
import desktop_uia as du  # noqa: E402
import record_desktop as rd  # noqa: E402

# ------------------------------------------------------------------ πώς φτιάχνεται
calls = []


def fake_runner(args, **kw):
    calls.append((args, kw))


rd.notify("Ξεκίνησε η καταγραφή", "κείμενο «με» \"εισαγωγικά\" & $μεταβλητή", runner=fake_runner).join(5)
ok(len(calls) == 1, "η ειδοποίηση τρέχει μία φορά")
args, kw = calls[0]
ok(args[0].lower().endswith("powershell.exe") and "-EncodedCommand" in args,
   "κρυφό powershell.exe με -EncodedCommand (χωρίς αρχείο script)")
ok("-ExecutionPolicy" not in args, "δεν παρακάμπτει την πολιτική PowerShell")
script = base64.b64decode(args[args.index("-EncodedCommand") + 1]).decode("utf-16-le")
ok("ToastNotificationManager" in script and "'silent', 'true'" in script,
   "ειδοποίηση των Windows, χωρίς ήχο")
ok(kw["env"]["TA_TOAST_TITLE"] == "Ξεκίνησε η καταγραφή"
   and kw["env"]["TA_TOAST_TEXT"] == "κείμενο «με» \"εισαγωγικά\" & $μεταβλητή",
   "τα κείμενα περνούν ως μεταβλητές περιβάλλοντος, όπως είναι")
ok("Ξεκίνησε" not in script, "τα κείμενα δεν μπαίνουν μέσα στο script")
ok(kw["creationflags"] & rd.CREATE_NO_WINDOW, "χωρίς παράθυρο κονσόλας")
ok(kw.get("timeout") == rd.TOAST_TIMEOUT, "με όριο χρόνου")


def broken_runner(args, **kw):
    raise OSError("δεν υπάρχει powershell")


t = rd.notify("x", "y", runner=broken_runner)
t.join(5)
ok(not t.is_alive(), "σφάλμα της ειδοποίησης δεν σταματά τίποτα")

slow = threading.Event()
t0 = rd.time.time()
t = rd.notify("x", "y", runner=lambda a, **k: slow.wait(2))
ok(rd.time.time() - t0 < 0.5, "η ειδοποίηση δεν καθυστερεί αυτόν που την καλεί")
rd.wait_notifications(5)
ok(not t.is_alive() and not rd._pending_toasts, "πριν από το τέλος περιμένει τις ειδοποιήσεις")

# ------------------------------------------------------------------ πότε βγαίνει
shown = []
real_notify = rd.notify
rd.notify = lambda title, text, runner=None: shown.append(title)
try:
    with tempfile.TemporaryDirectory() as tmp:
        dummy = types.SimpleNamespace(out=tmp)
        for event in ("armed", "started", "time_limit", "stopped", "error"):
            rd.Session.status(dummy, event)
    ok(shown == [rd.TOASTS["armed"][0], rd.TOASTS["started"][0], rd.TOASTS["time_limit"][0]],
       "ειδοποίηση σε: έτοιμος, Home (έναρξη), όριο χρόνου· όχι σε κάθε γραμμή")

    shown.clear()
    started = []
    session = types.SimpleNamespace(controls=de.Controls(), begin=lambda: started.append(1),
                                    stop_evt=threading.Event(), _suppress_up=set(),
                                    kl=types.SimpleNamespace(suppress_event=lambda: None))
    session.controls.on_key(de.START_KEY, set())             # Home already pressed
    data = types.SimpleNamespace(vkCode=rd.VK_END)
    rd.Session.kb_filter(session, rd.WM_KEYDOWN, data)
    ok(session.stop_evt.is_set() and shown == [rd.TOASTS["stopping"][0]],
       "End: σταματά και βγάζει αμέσως «Τέλος καταγραφής»")
finally:
    rd.notify = real_notify

ok("shellexperiencehost.exe" in du.EXCLUDED_EXES,
   "το παράθυρο της ειδοποίησης δεν καταγράφεται ως εφαρμογή")

# ------------------------------------------------------------------ πραγματική εμφάνιση (--live)
if "--live" in sys.argv:
    import subprocess
    probe = rd._TOAST_SCRIPT + r"""
Start-Sleep -Milliseconds 500
$h = [Windows.UI.Notifications.ToastNotificationManager]::History.GetHistory($env:TA_TOAST_APP)
foreach ($n in $h) { if ($n.Content.GetXml().Contains($env:TA_TOAST_TITLE)) { exit 0 } }
exit 3
"""
    title = f"Δοκιμή καταγραφέα {os.getpid()}"                # this run's notification only
    env = dict(os.environ, TA_TOAST_TITLE=title, TA_TOAST_TEXT="Δοκιμαστική ειδοποίηση",
               TA_TOAST_APP=rd.TOAST_APP_ID, TA_TOAST_SECONDS="5")
    enc = base64.b64encode(probe.encode("utf-16-le")).decode("ascii")
    r = subprocess.run([rd._powershell(), "-NoProfile", "-NonInteractive", "-EncodedCommand", enc],
                       env=env, creationflags=rd.CREATE_NO_WINDOW, capture_output=True,
                       timeout=rd.TOAST_TIMEOUT)
    ok(r.returncode == 0, f"τα Windows παρέδωσαν την ειδοποίηση (κωδικός {r.returncode})")

finish()
