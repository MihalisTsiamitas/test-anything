"""Δοκιμή σε ΠΡΑΓΜΑΤΙΚΑ Windows, από άκρη σε άκρη.

Ανοίγει τη δοκιμαστική εφαρμογή «Robot Test ERP» (test_app.ps1: WinForms μέσω του PowerShell που
υπάρχει σε κάθε Windows) και τρέχει πάνω της το ρομπότ με τα steps.yaml / data.csv αυτού του φακέλου:
  - παραγγελία 1: 8 γραμμές (οι 3 τελευταίες με κύλιση της λίστας)
  - παραγγελία 2: 2 γραμμές
  - παραγγελία 3: άγνωστος πελάτης -> πρέπει να βγει ΣΦΑΛΜΑ και να ακυρωθεί
Στο τέλος συγκρίνει τι αποθήκευσε ΠΡΑΓΜΑΤΙΚΑ η εφαρμογή με τα δεδομένα, ανεξάρτητα από το ρομπότ.

Διαρκεί ~1-2 λεπτά (και δεύτερη εκτέλεση με --resume). Μην αγγίζετε ποντίκι και πληκτρολόγιο όσο τρέχει.
Επιστρέφει 0 αν πέρασε, 1 αν απέτυχε, 3 αν δεν μπόρεσε να τρέξει (π.χ. δεν είναι Windows).
"""
import csv
import glob
import hashlib
import locale
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(os.path.dirname(HERE))
ROBOT = os.path.join(SKILL, "scripts", "testanything.py")
TITLE = "Robot Test ERP"
SKIP = 3
results = []


def ok(cond, msg):
    results.append((bool(cond), msg))
    print(("PASS " if cond else "FAIL ") + msg)


def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f, delimiter=";"))


def newest_run(work):
    runs = sorted(glob.glob(os.path.join(work, "runs", "*")))
    return runs[-1] if runs else None


def app_window_open():
    from pywinauto import Desktop
    return bool(Desktop(backend="win32").windows(title=TITLE, visible_only=True))


def main():
    if sys.platform != "win32":
        print("ΠΑΡΑΛΕΙΨΗ: η δοκιμή αυτή τρέχει μόνο σε Windows.")
        return SKIP
    import importlib.util
    if importlib.util.find_spec("pywinauto") is None:
        print("ΠΑΡΑΛΕΙΨΗ: λείπουν τα πακέτα. Τρέξτε: python -m pip install -r scripts/requirements.txt")
        return SKIP
    if app_window_open():
        print(f"Κλείστε πρώτα το ανοιχτό «{TITLE}» και ξανατρέξτε.")
        return 1

    work = tempfile.mkdtemp(prefix="robot_test_")
    for name in ("steps.yaml", "data.csv"):
        shutil.copy(os.path.join(HERE, name), work)
    received = os.path.join(work, "received.csv")
    print(f"Φάκελος δοκιμής (μένει για έλεγχο): {work}")

    app = subprocess.Popen(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-STA", "-File",
         os.path.join(HERE, "test_app.ps1"), "-OutFile", received],
        stdout=subprocess.PIPE, stderr=subprocess.PIPE, creationflags=0x08000000)  # χωρίς κονσόλα
    try:
        end = time.time() + 30
        while not app_window_open():
            if app.poll() is not None:
                err = app.stderr.read().decode(locale.getpreferredencoding(False), "replace")
                print("ΔΕΝ ΕΤΡΕΞΕ: η δοκιμαστική εφαρμογή δεν άνοιξε. Συνήθως φταίει πολιτική της "
                      "εταιρείας που μπλοκάρει τα PowerShell scripts.\n" + err[-800:])
                return SKIP
            if time.time() > end:
                print("ΔΕΝ ΕΤΡΕΞΕ: η δοκιμαστική εφαρμογή δεν εμφανίστηκε σε 30 δευτ.")
                return SKIP
            time.sleep(0.5)

        print("Μην αγγίζετε ποντίκι και πληκτρολόγιο για ~1 λεπτό. Ξεκινά σε 3 δευτ...")
        time.sleep(3)
        enc = {"capture_output": True, "text": True, "encoding": "utf-8", "errors": "replace",
               "env": {**os.environ, "PYTHONIOENCODING": "utf-8"}}
        chk = subprocess.run([sys.executable, ROBOT, "check", "steps.yaml", "data.csv"], cwd=work, **enc)
        ok(chk.returncode == 0, "check: τα δεδομένα της δοκιμής περνούν τον έλεγχο παραμέτρων")
        t0 = time.time()
        run = subprocess.run([sys.executable, ROBOT, "run", "steps.yaml", "data.csv"], cwd=work,
                             timeout=600, **enc)
        print(f"Το ρομπότ τελείωσε σε {time.time() - t0:.0f} δευτ. (κωδικός {run.returncode})")
        ok(app.poll() is None, "η εφαρμογή δεν κράσαρε")
        run_dir = newest_run(work)
        if not run_dir or not os.path.exists(os.path.join(run_dir, "results.csv")):
            ok(False, "το ρομπότ δεν έγραψε runs/.../results.csv:\n" + (run.stdout + run.stderr)[-1500:])
            return 1
        print(f"Φάκελος εκτέλεσης: {run_dir}")

        rows = read_csv(os.path.join(run_dir, "results.csv"))
        status = [r["Αποτέλεσμα"] for r in rows]
        ok(status == ["OK", "OK", "ΣΦΑΛΜΑ"], f"αποτελέσματα ανά παραγγελία: {status}")
        for r in rows:
            print(f"     εγγραφή {r['Εγγραφή']}: {r['Αποτέλεσμα']} | {r['Γραμμές']} γραμμές | "
                  f"{r['Επαλήθευση']} | {r['Βήμα']} {r['Μήνυμα'][:150]}")
        ok([r["Γραμμές"] for r in rows] == ["8", "2", "1"], "8 + 2 + 1 γραμμές")
        ok(len(rows) > 2 and "δεν βρέθηκε" in rows[2]["Μήνυμα"],
           "ο άγνωστος πελάτης έβγαλε ΣΦΑΛΜΑ με το μήνυμα της εφαρμογής")
        ok([r.get("Order no") for r in rows[:2]] == ["5001", "5002"],
           f"capture: οι αριθμοί που έδωσε η εφαρμογή: {[r.get('Order no') for r in rows[:2]]}")
        m = re.match(r"(\d+)", rows[0]["Επαλήθευση"]) if rows else None
        ok(m and int(m.group(1)) >= 2, f"επαλήθευση τιμών με ανάγνωση από τα Windows: {rows[0]['Επαλήθευση']}")
        ok([r["Αποθήκευση"] for r in rows] == ["ναι", "ναι", "ναι"],
           f"στήλη Αποθήκευση (το σφάλμα του 3ου ήρθε στο κλικ αποθήκευσης): {[r['Αποθήκευση'] for r in rows]}")
        rep = open(os.path.join(run_dir, "report.html"), encoding="utf-8").read()
        ok("5001" in rep and "ΣΦΑΛΜΑ" in rep and ("data:image/png;base64" in rep),
           "report.html: αποτελέσματα και ενσωματωμένη εικόνα του σφάλματος")
        bad = []
        for ln in open(os.path.join(run_dir, "SHA256SUMS.txt"), encoding="utf-8").read().splitlines():
            h, name = ln.split("  ", 1)
            with open(os.path.join(run_dir, name), "rb") as f:
                if hashlib.sha256(f.read()).hexdigest() != h:
                    bad.append(name)
        ok(not bad, "SHA256SUMS.txt: όλα τα αρχεία της εκτέλεσης επαληθεύονται" + (f" (διαφορές: {bad})" if bad else ""))

        # Συνέχεια μετά από διακοπή: τίποτα δεν πρέπει να καταχωρηθεί δεύτερη φορά
        with open(received, encoding="utf-8-sig") as f:
            before = f.read()
        time.sleep(1.1)
        rerun = subprocess.run([sys.executable, ROBOT, "run", "steps.yaml", "data.csv", "--resume"], cwd=work,
                               timeout=600, **enc)
        run2 = newest_run(work)
        rows2 = read_csv(os.path.join(run2, "results.csv")) if run2 and run2 != run_dir else []
        st2 = [r["Αποτέλεσμα"] for r in rows2]
        ok(st2 == ["ΠΑΡΑΛΕΙΨΗ", "ΠΑΡΑΛΕΙΨΗ", "ΕΛΕΓΧΟΣ"],
           f"--resume: οι 2 καταχωρημένες παραλείπονται, η 3η θέλει έλεγχο: {st2}"
           + ("" if st2 else "\n" + (rerun.stdout + rerun.stderr)[-1000:]))
        with open(received, encoding="utf-8-sig") as f:
            ok(f.read() == before, "--resume: η εφαρμογή δεν παρέλαβε τίποτα δεύτερη φορά")

        # Τι παρέλαβε ΠΡΑΓΜΑΤΙΚΑ η εφαρμογή, σε σύγκριση με τα δεδομένα (όπως τα κανονικοποιεί το check)
        sys.path.insert(0, os.path.join(SKILL, "scripts"))
        os.chdir(work)
        import testanything as R
        cfg, drows, records = R._load("steps.yaml", "data.csv")
        recs, _ = R.validate(cfg, drows, records)
        got = {}
        for r in read_csv(received):
            got.setdefault(r["Αριθμός"], []).append(r)
        ok(sorted(got) == ["5001", "5002"], f"η εφαρμογή αποθήκευσε μόνο τις 2 σωστές παραγγελίες: {sorted(got)}")
        for no, rec in (("5001", recs[0]), ("5002", recs[1])):
            want = [(rec[0]["Customer"], rec[0]["Date"], ln["Item"], ln["Quantity"], ln["Price"])
                    for ln in rec]
            have = [(r["Πελάτης"], r["Ημερομηνία"], r["Είδος"], r["Ποσότητα"], r["Τιμή"])
                    for r in got.get(no, [])]
            diff = [(w, h) for w, h in zip(want, have) if w != h]
            ok(len(want) == len(have) and not diff,
               f"παραγγελία {no}: η εφαρμογή παρέλαβε ακριβώς τις {len(want)} γραμμές"
               + (f" (διαφορές: {diff[:3]}, παρέλαβε {len(have)})" if diff or len(want) != len(have) else ""))
    finally:
        if app.poll() is None:
            app.kill()
    failed = [m for c, m in results if not c]
    print(f"\nΔοκιμή Windows: {len(results) - len(failed)}/{len(results)} πέρασαν. "
          f"Αρχεία: {work} (runs/…: results.csv, report.html, robot_run.log, εικόνες· received.csv)")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
