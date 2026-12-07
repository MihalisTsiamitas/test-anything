"""Δοκιμή: καταγραφέας επιφάνειας εργασίας (record_desktop.py) χωρίς οθόνη.

Λογική (desktop_events): Home/End, πλήκτρα, κείμενο, εφαρμογή κάθε συμβάντος, κομμάτια ανά
εφαρμογή, πρόχειρα YAML, σύνοψη. Worker (desktop_uia) με ψεύτικο UI Automation: όνομα επιλογής
μενού που έκλεισε, τελική τιμή πεδίου (αυτόματη συμπλήρωση), κωδικός ως ***, εκκίνηση εφαρμογής.
"""
import json
import os
import queue
import sys
import threading
import types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "scripts"))
for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

import desktop_events as de  # noqa: E402

results = []


def ok(cond, msg):
    results.append((bool(cond), msg))
    print(("PASS " if cond else "FAIL ") + msg)


# ------------------------------------------------------------------ Home / End
c = de.Controls()
ok(c.on_key("end", set()) == "ignore", "πριν από το Home: το End αγνοείται")
ok(c.on_key("home", {"ctrl"}) == "ignore", "Ctrl+Home δεν ξεκινά την καταγραφή")
ok(c.on_key("home", set()) == "start", "Home ξεκινά την καταγραφή")
ok(c.on_key("home", set()) == "record", "Home κατά την καταγραφή = κανονικό πλήκτρο")
ok(c.on_key("end", {"shift"}) == "record", "Shift+End κατά την καταγραφή = κανονικό πλήκτρο")
ok(c.on_key("end", set()) == "stop", "End σταματά την καταγραφή")
ok(c.on_key("home", set()) == "ignore", "μετά το τέλος τίποτα δεν ξαναξεκινά")
c2 = de.Controls()
c2.on_key("home", set())
ok(c2.on_key("f12", {"ctrl", "shift"}) == "stop", "Ctrl+Shift+F12 σταματά (έκτακτη διακοπή)")

# ------------------------------------------------------------------ πλήκτρα
k = de.KeyTracker()
ok(k.press(None, "a", 0x41) == ("char", "a"), "γράμμα -> χαρακτήρας")
ok(k.press(None, "α", 0x41) == ("char", "α"), "ελληνικό γράμμα -> χαρακτήρας")
ok(k.press("enter") == ("key", "{ENTER}"), "Enter -> {ENTER}")
ok(k.press("space", " ") == ("char", " "), "κενό -> χαρακτήρας")
k.press("ctrl_l")
ok(k.press(None, "\x13", 0x53) == ("key", "^s"), "Ctrl+S -> ^s")
k.press("shift")
ok(k.press(None, None, 0x53) == ("key", "^+s"), "Ctrl+Shift+S -> ^+s")
k.release("shift")
k.release("ctrl_l")
k.press("cmd")
ok(k.release("cmd") == ("key", "{VK_LWIN}"), "Win μόνο του (άνοιγμα Έναρξης) -> {VK_LWIN}")
k.press("cmd")
ok(k.press(None, "r", 0x52) == ("key", "{VK_LWIN down}r{VK_LWIN up}"), "Win+R -> πλήκτρα Win")
ok(k.release("cmd") is None, "Win μετά από Win+R δεν ξαναγράφεται")
k.press("alt_l")
ok(k.release("alt_l") == ("key", "{VK_MENU}"), "Alt μόνο του (γραμμή μενού) -> {VK_MENU}")
k.press("ctrl_l")
k.press("alt_gr")
ok(k.press(None, "€", 0x45) == ("char", "€"), "AltGr+E -> χαρακτήρας €, όχι συντόμευση")
k.release("alt_gr")
k.release("ctrl_l")
k.press("shift")
ok(k.press("end") == ("key", "+{END}"), "Shift+End -> +{END}")
k.release("shift")

# ------------------------------------------------------------------ κείμενο
b = de.TextBuffer()
for ch in "abcx":
    b.add(ch, {"label": "Όνομα"})
ok(b.backspace(), "Backspace σβήνει γράμμα που μόλις γράφτηκε")
ok(b.flush() == {"text": "abc", "field": {"label": "Όνομα"}}, "κείμενο με το πεδίο του")
ok(b.flush() is None and not b.backspace(), "άδειο μετά το flush")
b.add("s", {"label": "Password", "password": True})
b.add("1", {"label": "Password", "password": True})
ok(b.flush()["text"] == de.MASK, "πεδίο κωδικού -> ***")
long_value = de.clip_value("x" * 5000)
ok(long_value.endswith("…") and len(long_value) == de.MAX_VALUE_CHARS + 1, "πολύ μεγάλη τιμή κόβεται")
ok(de.clip_value("secret", password=True) == de.MASK, "τιμή κωδικού -> ***")

# ------------------------------------------------------------------ εφαρμογές και τίτλοι
ok(de.app_key("SearchHost.exe", 10, "Windows.UI.Core.CoreWindow") == "shell", "αναζήτηση = Windows")
ok(de.app_key("explorer.exe", 4, "Shell_TrayWnd") == "shell", "γραμμή εργασιών = Windows")
ok(de.app_key("explorer.exe", 4, "#32770") == "shell", "παράθυρο Εκτέλεση = Windows")
ok(de.app_key("explorer.exe", 4, "CabinetWClass") == "explorer", "φάκελος = Εξερεύνηση")
ok(de.app_key("explorer.exe", 4, "#32770", "CabinetWClass") == "explorer",
   "διάλογος φακέλου = Εξερεύνηση")
ok(de.app_key("EXCEL.EXE", 77, "XLMAIN") == "excel#77", "Excel -> excel#pid")
ok(de.stable_title("*Untitled - Notepad") == "Notepad", "τίτλος χωρίς όνομα αρχείου (Notepad)")
ok(de.stable_title("55.txt - Visual Studio Code") == "Visual Studio Code", "τίτλος VS Code")
ok(de.stable_title("Documents") == "Documents", "τίτλος χωρίς « - » μένει ίδιος")


# ------------------------------------------------------------------ κομμάτια και πρόχειρα
def ev(t, typ, app, **kw):
    return {"t": t, "type": typ, "app": app, **kw}


FID = "42-1-7"
FILE_FIELD = {"label": "File name:", "control_type": "Edit", "fid": FID}
events = [
    ev(0.5, "click", "shell", name="Type here to search", control_type="Button", button="left"),
    ev(1.0, "field_value", "shell", field={"label": "Search box", "fid": "9"}, value="notepad"),
    ev(1.2, "key", "shell", keys="{ENTER}"),
    ev(2.0, "app_started", "notepad#7", exe="C:\\Windows\\notepad.exe",
       command_line='"C:\\Windows\\notepad.exe"'),
    ev(2.5, "text", "notepad#7", text="hello", window_title="Untitled - Notepad",
       window_kind="main", field={"label": "Text Editor", "control_type": "Document", "fid": "1"}),
    ev(3.0, "click", "notepad#7", name="File", control_type="MenuItem", button="left",
       rel=[20, 40], window_kind="main", window_title="*Untitled - Notepad"),
    ev(3.4, "click", "notepad#7", name="Save As...", control_type="MenuItem", button="left",
       rel=[50, 90], window_kind="menu", window_title=""),
    ev(3.9, "window_opened", "notepad#7", kind="form", title="Save As", hwnd=55),
    ev(4.2, "key", "notepad#7", keys="{RIGHT}", fid=FID),
    ev(4.3, "key", "notepad#7", keys="{BACKSPACE}", fid=FID),
    ev(4.4, "text", "notepad#7", text="te", field=FILE_FIELD),
    ev(4.8, "field_value", "notepad#7", field=FILE_FIELD, value="test.txt", before="*.txt"),
    ev(4.9, "key", "notepad#7", keys="{ENTER}"),
    ev(5.5, "click", "code#9", name="Explorer", control_type="TabItem", button="left",
       rel=[10, 100], window_kind="main", window_title="55.txt - Visual Studio Code"),
    ev(6.0, "click", "notepad#7", name="Close", control_type="Button", button="left",
       rel=[900, 10], window_kind="main", window_title="test.txt - Notepad"),
]
pieces = de.split_pieces(events)
ok([p["app"] for p in pieces] == ["notepad#7", "code#9", "notepad#7"],
   "κομμάτια με τη σειρά: Notepad, VS Code, ξανά Notepad")
ok(pieces[0]["started"]["exe"].endswith("notepad.exe"), "το 1ο κομμάτι ξέρει πώς άνοιξε η εφαρμογή")
ok(len(pieces[0]["via"]) == 3, "οι κινήσεις στα Windows πριν από την εφαρμογή κρατιούνται ως via")
ok("typed «notepad» in «Search box»" in de.describe_via(pieces[0]["via"]),
   "via: τι γράφτηκε στην αναζήτηση")
ok(de.piece_title(pieces[0]) == "Notepad", "τίτλος κομματιού: σταθερό μέρος του κύριου παραθύρου")
RUN_FIELD = {"label": "Open:", "control_type": "Edit", "fid": "r1"}
run_box = [ev(0.1, "key", "shell", keys="{VK_LWIN down}r{VK_LWIN up}"),
           ev(0.6, "text", "shell", text="notepad", field=RUN_FIELD),
           ev(0.9, "key", "shell", keys="{ENTER}")]
ok(de.describe_via(run_box) == "pressed Win+R; typed «notepad» in «Open:»; pressed {ENTER}",
   "via: πλήκτρα και πληκτρολόγηση στο Run (όχι μόνο κλικ και τελικές τιμές)")
ok(de.describe_via(run_box + [ev(1.0, "field_value", "shell", field=RUN_FIELD, value="notepad")])
   .count("notepad") == 1, "via: το ίδιο πεδίο μία φορά")
ok(de.describe(run_box[0]) == "Πλήκτρο Win+R", "σύνοψη: Win+R αντί για {VK_LWIN down}r{VK_LWIN up}")

dr = de.to_draft_events(pieces[0]["events"])
texts = [d for d in dr if d["type"] == "text"]
ok(any(d["text"] == "test.txt" and d["field"]["label"] == "File name:" for d in texts),
   "όνομα αρχείου = τελική τιμή πεδίου (όχι μόνο τα πλήκτρα)")
ok(not any(d.get("keys") in ("{RIGHT}", "{BACKSPACE}") for d in dr),
   "τα πλήκτρα διόρθωσης του πεδίου δεν μπαίνουν στα βήματα")
ok(any(d["type"] == "text" and d["text"] == "hello" for d in dr), "κείμενο εγγράφου κρατιέται")
menu = [d for d in dr if d.get("name") == "Save As..."]
ok(menu and menu[0]["window"] == "menu" and menu[0]["x"] == 50, "κλικ μενού με όνομα και θέση")
ok(sum(1 for d in texts if d["field"]["label"] == "File name:") == 1,
   "το πεδίο γεμίζει μία φορά (όχι και από το field_value)")

draft = de.piece_draft(pieces[0], lambda title, evs: f"app: \"{title}\"\nsteps:\n  - x: 1\n")
ok('start: "\\"C:\\\\Windows\\\\notepad.exe\\""' in draft, "πρόχειρο με start: (γραμμή εντολής)")
ok("# opened from Windows:" in draft and draft.index("start:") < draft.index("steps:"),
   "start και via αμέσως μετά το app:")

try:
    import testanything
    real = de.piece_draft(pieces[0], testanything.draft_yaml)
    ok('click: "Save As..."' in real and "in the menu/list" in real,
       "πραγματικό πρόχειρο: «Save As...» ως βήμα μενού")
    ok('"File name:": "test.txt"' in real, "πραγματικό πρόχειρο: fill με το όνομα αρχείου")
    ok(real.splitlines()[2].startswith("start:"), "πραγματικό πρόχειρο: start: μετά το app:")
except SystemExit:
    ok(True, "testanything δεν φορτώνει εδώ (όχι Windows): παράλειψη πραγματικού προχείρου")

rec = {"started": "2026-12-06T15:43:33.000", "events": events + [
    ev(7.0, "click", "notepad#7", name="OK", button="left", x=5, y=5),
    ev(7.2, "click", "notepad#7", name="OK", button="left", x=6, y=5)]}
lines = de.summary_lines(rec)
ok(lines[0].startswith("15:43:33  [Windows] Κλικ «Type here to search»"),
   "σύνοψη με ώρα και εφαρμογή")
ok(any("Πεδίο «File name:» = «test.txt»" in ln for ln in lines), "σύνοψη: τελική τιμή πεδίου")
ok(any("Άνοιξε η εφαρμογή" in ln and "notepad.exe" in ln for ln in lines),
   "σύνοψη: εκκίνηση εφαρμογής")
ok(any("Διπλό κλικ «OK»" in ln for ln in lines), "σύνοψη: δύο γρήγορα κλικ = διπλό κλικ")


# ------------------------------------------------------------------ Worker με ψεύτικο UIA (μόνο Windows)
class FakeUia:
    def __init__(self):
        self.focus, self.values, self.at, self.work = None, {}, None, {300}

    def element_at(self, x, y):
        return self.at, self.at

    def focused(self):
        return self.focus, self.focus

    def value(self, e, ct=""):
        return self.values.get((e or {}).get("fid"))

    def has_work_controls(self, hwnd):
        return hwnd in self.work

    def popup_text(self, hwnd):
        return "Replace it?", ["Yes", "No"]

    def wake_chromium(self, hwnd):
        pass

    def in_scrollbar(self, x, y):
        return False

    def scrollable_at(self, x, y):
        return None, None, None

    def scroll_of(self, e):
        return None


WIN = {100: {"title": "Untitled - Notepad", "class": "Notepad", "pid": 7, "owner": 0},
       200: {"title": "", "class": "#32768", "pid": 7, "owner": 0},
       300: {"title": "Save As", "class": "#32770", "pid": 7, "owner": 100},
       400: {"title": "Confirm Save As", "class": "#32770", "pid": 7, "owner": 300},
       500: {"title": "Claude", "class": "Chrome_WidgetWin_1", "pid": 99, "owner": 0},
       600: {"title": "Open", "class": "#32770", "pid": 7, "owner": 100},
       650: {"title": "Save As", "class": "#32770", "pid": 7, "owner": 100},
       700: {"title": "", "class": "Auto-Suggest Dropdown", "pid": 7, "owner": 0,
             "style": 0x80000000},
       710: {"title": "", "class": "DropDownX", "pid": 7, "owner": 0, "style": 0x80000000}}
FG = [100]                                                  # the window in front


def props(hwnd):
    w = WIN.get(hwnd)
    if not w:
        return None
    style = w.get("style", 0 if w["class"] == "#32768" else 0x00C00000)
    return {"hwnd": hwnd, "owner_class": "", "style": style, "rect": [0, 0, 800, 600],
            "visible": True, **w}


class FakeSession:
    def __init__(self):
        self.q, self.lock, self.t0, self.own_pid = queue.Queue(), threading.Lock(), 999.0, 1
        self.events, self.apps, self.asked = [], {}, []
        self.proc = types.SimpleNamespace(ask=self.asked.append)

    def add(self, e, ts):
        e["t"] = round(ts - self.t0, 2)
        self.events.append(e)

    def status(self, event, **data):
        pass

    def error(self, text):
        self.events.append({"type": "error", "error": text})


def of_type(s, typ, **match):
    return [e for e in s.events if e["type"] == typ and all(e.get(k) == v for k, v in match.items())]


def worker_tests():
    import desktop_uia as du
    du.window_props = props
    du.exe_path = lambda pid: {7: "C:\\Windows\\notepad.exe", 99: "C:\\x\\claude.exe"}.get(pid, "")
    du.process_started = lambda pid: 1000.0
    du.main_window = lambda pid: 100
    du.pid_of = lambda hwnd: (WIN.get(hwnd) or {}).get("pid", 0)
    du.win32gui = types.SimpleNamespace(GetWindowRect=lambda h: (10, 20, 810, 620),
                                        GetWindowText=lambda h: WIN.get(h, {}).get("title", ""))
    du.ctypes = types.SimpleNamespace(windll=types.SimpleNamespace(
        user32=types.SimpleNamespace(GetForegroundWindow=lambda: FG[0])))
    s = FakeSession()
    w = du.Worker(s)
    w.uia = FakeUia()

    w.on_winevent(1001.0, {"event": du.EVENT_SYSTEM_FOREGROUND, "hwnd": 100})
    started = of_type(s, "app_started")
    ok(started and s.asked == [7], "νέα εφαρμογή -> app_started και ερώτηση γραμμής εντολής")
    w.on_proc(1001.5, {"pid": 7, "command_line": "notepad.exe C:\\t\\a.txt", "parent_pid": 4})
    ok(started and started[0].get("command_line") == "notepad.exe C:\\t\\a.txt",
       "γραμμή εντολής συμπληρώνεται")

    w.uia.focus = {"name": "Save As...", "control_type": "MenuItem", "rect": [10, 60, 200, 80],
                   "pid": 7, "fid": "m1", "automation_id": "", "class_name": ""}
    w.on_winevent(1002.0, {"event": du.EVENT_OBJECT_FOCUS, "hwnd": 200})
    w.on_click(1002.3, {"x": 50, "y": 70, "root": 200, "button": "left"})
    click = of_type(s, "click")[-1]
    ok(click.get("name") == "Save As..." and click.get("source") == "menu"
       and click.get("window_kind") == "menu", "κλικ σε μενού που έκλεισε: όνομα από το focus")
    ok(click.get("rel") == [40, 50], "θέση σε σχέση με το κύριο παράθυρο")

    w.uia.focus = {"name": "File name:", "label": "File name:", "control_type": "Edit", "pid": 7,
                   "fid": "f1", "rect": [0, 0, 10, 10], "automation_id": "1001",
                   "class_name": "Edit", "password": False}
    w.uia.values["f1"] = "*.txt"
    w.on_winevent(1003.0, {"event": du.EVENT_OBJECT_FOCUS, "hwnd": 300})
    for ch in "te":
        w.on_char(1003.2, {"char": ch, "fg": 300})
    w.uia.values["f1"] = "test.txt"                         # αυτόματη συμπλήρωση
    w.on_key(1003.5, {"keys": "{ENTER}", "fg": 300})
    w.uia.values.pop("f1")                                  # το παράθυρο έκλεισε
    w.uia.focus = {"name": "Text Editor", "control_type": "Document", "pid": 7, "fid": "d1",
                   "rect": [0, 0, 1, 1]}
    w.on_winevent(1004.0, {"event": du.EVENT_OBJECT_FOCUS, "hwnd": 100})
    fv = of_type(s, "field_value")
    ok(fv and fv[0]["value"] == "test.txt" and fv[0]["before"] == "*.txt",
       "τελική τιμή πεδίου κρατιέται και όταν το παράθυρο έκλεισε")
    txt = of_type(s, "text")
    ok(txt and txt[0]["text"] == "te" and txt[0]["field"]["label"] == "File name:",
       "πληκτρολόγηση με το πεδίο της")

    w.uia.focus = {"name": "Password", "label": "Password", "control_type": "Edit", "pid": 7,
                   "fid": "p1", "rect": [0, 0, 1, 1], "password": True}
    w.uia.values["p1"] = ""
    w.on_winevent(1005.0, {"event": du.EVENT_OBJECT_FOCUS, "hwnd": 300})
    for ch in "secret":
        w.on_char(1005.1, {"char": ch, "fg": 300})
    w.uia.values["p1"] = "secret"
    w.uia.focus = {"name": "OK", "control_type": "Button", "pid": 7, "fid": "b1",
                   "rect": [0, 0, 1, 1]}
    w.on_winevent(1005.5, {"event": du.EVENT_OBJECT_FOCUS, "hwnd": 300})
    dump = json.dumps(s.events, ensure_ascii=False)
    ok("secret" not in dump and de.MASK in dump, "κωδικός: ούτε κείμενο ούτε τιμή, μόνο ***")

    w.on_winevent(1006.0, {"event": du.EVENT_OBJECT_SHOW, "hwnd": 400})
    msg = of_type(s, "window_opened", kind="message")
    ok(msg and msg[0]["buttons"] == ["Yes", "No"], "νέο μήνυμα: κείμενο και κουμπιά")
    w.on_winevent(1006.5, {"event": du.EVENT_OBJECT_SHOW, "hwnd": 300})
    form = of_type(s, "window_opened", kind="form")
    ok(form and form[0]["title"] == "Save As", "νέο παράθυρο με πεδία = φόρμα")
    w.on_winevent(1006.8, {"event": du.EVENT_OBJECT_HIDE, "hwnd": 300})
    ok(of_type(s, "window_closed", title="Save As"), "κλείσιμο παραθύρου καταγράφεται")
    n = len(s.events)
    w.on_click(1007.0, {"x": 1, "y": 1, "root": 500, "button": "left"})
    w.on_key(1007.1, {"keys": "{ENTER}", "fg": 500})
    ok(len(s.events) == n, "τίποτα από το παράθυρο του Claude")
    live_fixes(w, s)
    ok(not of_type(s, "error"), "χωρίς σφάλματα στον Worker")


EDITOR = {"name": "Text Editor", "control_type": "Edit", "rect": [0, 0, 800, 600], "pid": 7,
          "fid": "d1", "automation_id": "15", "class_name": "Edit"}


def file_name_field(fid):
    return {"name": "File name:", "label": "File name:", "control_type": "Edit", "pid": 7,
            "fid": fid, "rect": [0, 0, 10, 10], "automation_id": "1001", "class_name": "Edit",
            "password": False}


def live_fixes(w, s):
    """Cases seen in the live test with Notepad (06/12/2026)."""
    import desktop_uia as du
    # the menu closes at once on click: the element now under the mouse is the editor below it
    w.uia.at = {"name": "Save As...", "control_type": "MenuItem", "rect": [10, 60, 200, 80],
                "pid": 7, "fid": "m2", "automation_id": "", "class_name": ""}
    w.on_hover(1010.0, {"x": 20, "y": 70})
    w.uia.at = EDITOR
    w.on_click(1010.5, {"x": 100, "y": 70, "root": 200, "button": "left"})
    click = of_type(s, "click")[-1]
    ok(click.get("name") == "Save As..." and click.get("source") == "hover",
       "κλικ σε μενού που έκλεισε αμέσως: το στοιχείο που ήταν κάτω από το ποντίκι")
    w.uia.at = None

    # Enter closes the dialog: what is read after it is empty, the value before it counts
    FG[0] = 300
    w.uia.focus = file_name_field("f2")
    w.uia.values["f2"] = "*.txt"
    w.on_winevent(1011.0, {"event": du.EVENT_OBJECT_FOCUS, "hwnd": 300})
    for ch in "note.txt":
        w.on_char(1011.2, {"char": ch, "fg": 300})
    w.uia.values["f2"] = "C:\t\note.txt"
    w.refresh_field()                                       # read while the user paused
    w.uia.values["f2"] = ""                                 # the dialog is closing
    w.on_key(1012.0, {"keys": "{ENTER}", "fg": 300})
    w.uia.focus = EDITOR
    w.on_winevent(1012.5, {"event": du.EVENT_OBJECT_FOCUS, "hwnd": 100})
    fv = of_type(s, "field_value")[-1]
    ok(fv["field"]["fid"] == "f2" and fv["value"] == "C:\t\note.txt",
       "Enter που κλείνει το παράθυρο: μένει η τιμή πριν από το Enter")

    # a dialog whose fields appear a moment after the window: message at first, then a form
    FG[0] = 600
    w.on_winevent(1013.0, {"event": du.EVENT_OBJECT_SHOW, "hwnd": 600})
    opened = of_type(s, "window_opened", title="Open")
    w.uia.focus = file_name_field("f3")
    w.on_winevent(1013.5, {"event": du.EVENT_OBJECT_FOCUS, "hwnd": 600})
    ok(opened and opened[0]["kind"] == "form" and "buttons" not in opened[0],
       "παράθυρο με πεδίο που πήρε το focus = φόρμα, όχι μήνυμα")
    w.on_winevent(1014.0, {"event": du.EVENT_OBJECT_SHOW, "hwnd": 650})
    w.uia.work.add(650)
    for _, fn in list(w.later):
        fn()
    opened = of_type(s, "window_opened", title="Save As")
    ok(opened and opened[-1]["kind"] == "form",
       "παράθυρο που γέμισε με πεδία λίγο μετά = φόρμα (δεύτερος έλεγχος)")

    n = len(of_type(s, "window_opened"))
    w.on_winevent(1015.0, {"event": du.EVENT_OBJECT_SHOW, "hwnd": 700})
    w.on_winevent(1015.1, {"event": du.EVENT_OBJECT_SHOW, "hwnd": 710})
    ok(len(of_type(s, "window_opened")) == n,
       "λίστες αυτόματης συμπλήρωσης και αναδυόμενα χωρίς τίτλο: όχι παράθυρο εργασίας")

    FG[0] = 100
    w.on_key(1016.0, {"keys": "{VK_LWIN down}r{VK_LWIN up}", "fg": 100})
    ok(of_type(s, "key")[-1]["app"] == de.SHELL_ID,
       "Win+πλήκτρο = ενέργεια των Windows, όχι της εφαρμογής που είναι μπροστά")
    n = len(of_type(s, "key"))
    w.on_key(1016.5, {"keys": "{VK_LWIN down}e{VK_LWIN up}", "fg": 500})
    ok(len(of_type(s, "key")) == n + 1 and of_type(s, "key")[-1]["app"] == de.SHELL_ID,
       "Win+πλήκτρο καταγράφεται και όταν μπροστά είναι το παράθυρο του Claude")


if sys.platform == "win32":
    worker_tests()
else:
    ok(True, "Worker: παράλειψη (όχι Windows)")

failed = [m for c_, m in results if not c_]
print(f"\n{len(results) - len(failed)} πέρασαν, {len(failed)} απέτυχαν")
sys.exit(1 if failed else 0)
