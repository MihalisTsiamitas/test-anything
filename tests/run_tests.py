"""Όλες οι δοκιμές του test-anything, με μία εντολή.

  python run_tests.py             -> δοκιμές λογικής (προσομοίωση, ~2-3 λεπτά). Δεν ανοίγουν και δεν
                                     πατούν τίποτα στην οθόνη· τρέχουν σε οποιονδήποτε υπολογιστή.
  python run_tests.py --windows   -> και δοκιμή σε ΠΡΑΓΜΑΤΙΚΑ Windows: ανοίγει τη δοκιμαστική
                                     εφαρμογή «Robot Test ERP» και το ρομπότ την χειρίζεται (~1 λεπτό,
                                     μην αγγίζετε ποντίκι/πληκτρολόγιο).

Επιστρέφει 0 αν πέρασαν όλες, 1 αν απέτυχε κάποια.
"""
import os
import subprocess
import sys
import time

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

HERE = os.path.dirname(os.path.abspath(__file__))
LOGIC_TESTS = [
    ("Μενού, νέα παράθυρα, γκρίζα κουμπιά, δεξί/διπλό κλικ", "test_windows_and_menus.py"),
    ("Καταγραφή -> πρόχειρο YAML -> επανάληψη", "test_recording.py"),
    ("Καταγραφέας επιφάνειας εργασίας: Home/End, όλες οι εφαρμογές, πεδία, μενού, κωδικοί",
     "test_desktop_recording.py"),
    ("Καθολικοί έλεγχοι (επαλήθευση τιμών, κάλυψη, γραμμή κατάστασης…)", "test_checks.py"),
    ("Παραδείγματα: καταχώριση με γραμμές, δοκιμή θετική/αρνητική, μηνύματα", "test_examples.py"),
    ("Σενάριο «Robot Test ERP» σε προσομοίωση (ίδιο με τη δοκιμή Windows)", "test_robot_test_erp.py"),
    ("Ασφάλεια: διακοπή, --resume, επανάληψη, βήμα-βήμα, φάκελος/αναφορά, ταχύτητα, expect_error", "test_safety.py"),
    ("Εντοπιστές, αποθήκη στοιχείων, «Δείξε μου», check --live, Excel", "test_locators.py"),
    ("Κλείσιμο εφαρμογής στο τέλος (closes_app), ξανάνοιγμα με start:", "test_close_app.py"),
    ("Συντομεύσεις (Ctrl+V κ.ά.) ανεξάρτητες από τη διάταξη πληκτρολογίου", "test_keyboard_layout.py"),
    ("Ειδοποιήσεις των Windows του καταγραφέα (Home = έναρξη, End = τέλος)", "test_notify.py"),
    ("Ακριβής θέση κύλισης: ροδέλα / σύρσιμο μπάρας -> scroll_to", "test_scroll_position.py"),
    ("Έλεγχος αποτελέσματος βήματος (then:), πρόχειρο, στοιχεία οθόνης στο σφάλμα",
     "test_step_then.py"),
    ("Γρήγορη ανάγνωση στοιχείων: μία ερώτηση UIA ανά παράθυρο", "test_uia_fast.py"),
]
SKIP = 3            # κωδικός εξόδου «παράλειψη» (π.χ. δεν είναι Windows)


def run_logic():
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    total_ok = total_fail = 0
    all_ok = True
    for title, name in LOGIC_TESTS:
        t0 = time.time()
        try:
            p = subprocess.run([sys.executable, os.path.join(HERE, name)], capture_output=True,
                               text=True, encoding="utf-8", errors="replace", env=env, timeout=600)
            out, code = p.stdout + p.stderr, p.returncode
        except subprocess.TimeoutExpired:
            out, code = "FAIL η δοκιμή δεν τελείωσε σε 10 λεπτά", 1
        passed = [ln for ln in out.splitlines() if ln.startswith("PASS")]
        failed = [ln for ln in out.splitlines() if ln.startswith("FAIL")]
        ok = code == 0 and not failed
        all_ok &= ok
        total_ok += len(passed)
        total_fail += len(failed)
        print(f"{'OK  ' if ok else 'ΛΑΘΟΣ'} {title}: {len(passed)} πέρασαν"
              f"{f', {len(failed)} απέτυχαν' if failed else ''} ({time.time() - t0:.0f} δευτ.)")
        for ln in failed:
            print("      " + ln)
        if code != 0 and not failed:            # π.χ. σφάλμα Python πριν από τους ελέγχους
            tail = [ln for ln in out.splitlines() if ln.strip()][-8:]
            print("      " + "\n      ".join(tail))
    print(f"\nΔοκιμές λογικής: {total_ok} έλεγχοι πέρασαν, {total_fail} απέτυχαν.")
    return all_ok


def run_windows():
    print("\n--- Δοκιμή σε πραγματικά Windows ---")
    code = subprocess.call([sys.executable, os.path.join(HERE, "windows", "test_windows.py")])
    if code == SKIP:
        print("Η δοκιμή σε Windows παραλείφθηκε (δείτε τον λόγο παραπάνω).")
        return True
    return code == 0


if __name__ == "__main__":
    ok = run_logic()
    if "--windows" in sys.argv:
        ok = run_windows() and ok
    print("\nΑΠΟΤΕΛΕΣΜΑ: " + ("ΟΛΑ ΚΑΛΑ" if ok else "ΥΠΑΡΧΟΥΝ ΑΠΟΤΥΧΙΕΣ"))
    sys.exit(0 if ok else 1)
