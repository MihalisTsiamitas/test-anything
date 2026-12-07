"""Δοκιμή: ακριβής θέση κύλισης.

Καταγραφέας: ροδέλα ή σύρσιμο της μπάρας κύλισης -> συμβάν scroll_pos με τη θέση (%) της λίστας
όταν σταματήσει η κύλιση (όχι μόνο «κλικ στο Position»). Πρόχειρο: scroll_to με την ακριβή θέση
αντί για ροδέλα / κλικ στη μπάρα. Αυτοματισμός: scroll_to βάζει τη λίστα ακριβώς σε αυτή τη θέση
(ScrollPattern) και ελέγχει ότι έφτασε εκεί.
"""
import os
import queue
import sys
import tempfile
import threading
import types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fakes  # noqa: E402
from fakes import El, Win, W  # noqa: E402

sys.path.insert(0, sys.argv[1] if len(sys.argv) > 1 else fakes.SCRIPTS)
try:                                     # before fakes.install(): needs the real pywin32
    import desktop_uia as du  # noqa: E402
except ImportError:
    du = None                            # not Windows: the Worker part is skipped
fakes.install()
os.chdir(tempfile.mkdtemp())
import desktop_events as de  # noqa: E402
import testanything as R  # noqa: E402

R.PAUSE, R.WAIT_AFTER_CLICK, R.WAIT_AFTER_FIELD, R.FIND_TIMEOUT = 0, 0.2, 0.05, 1
R.HUMAN_PACE, R.NOTIFY, R.SCREENSHOT_ON_MESSAGE = 0, False, False
results = []


def ok(cond, msg):
    results.append((bool(cond), msg))
    print(("PASS " if cond else "FAIL ") + msg)


def raises(fn, exc, word=""):
    try:
        fn()
    except exc as e:
        return word in str(e)
    return False


# ================================================ 1. πρόχειρο και σύνοψη (desktop_events)
APP = "explorer#5"
LIST = {"name": "Items View", "control_type": "List", "automation_id": "", "class_name": ""}


def ev(t, typ, **kw):
    return {"t": t, "type": typ, "app": APP, "window_kind": "main",
            "window_title": "Downloads", **kw}


wheel_then_pos = [ev(1.0, "click", name="Downloads", control_type="TreeItem", button="left",
                     rel=[80, 254]),
                  ev(2.0, "scroll", steps=-1, rel=[600, 400]),
                  ev(2.1, "scroll", steps=-1, rel=[600, 400]),
                  ev(2.1, "scroll_pos", target=LIST, h=None, v=37.5, rel=[600, 400])]
dr = de.to_draft_events(wheel_then_pos)
ok([d["type"] for d in dr] == ["click", "scroll_to"],
   f"ροδέλα + θέση -> ένα scroll_to (όχι ροδέλα): {[d['type'] for d in dr]}")
ok(dr[-1]["target"] == "type:List and name:'Items View'" and dr[-1]["v"] == 37.5,
   f"scroll_to: εντοπιστής της λίστας και κάθετη θέση: {dr[-1]}")

drag = [ev(3.0, "click", name="Position", control_type="Thumb", button="left", scrollbar=True,
           rel=[1180, 280]),
        ev(3.8, "scroll_pos", target=LIST, h=None, v=60.1, rel=[1180, 280])]
dr = de.to_draft_events(drag)
ok([d["type"] for d in dr] == ["scroll_to"] and dr[0]["v"] == 60.1,
   "σύρσιμο της μπάρας -> scroll_to 60.1% (όχι κλικ στο «Position»)")
dr = de.to_draft_events(drag[:1])
ok(dr == [], "κλικ στη μπάρα χωρίς μετακίνηση -> κανένα βήμα")

line = de.describe(drag[1])
ok(line == "Θέση κύλισης «Items View»: κάθετα 60,1%", f"σύνοψη: {line}")
both = de.describe(ev(4, "scroll_pos", target={"control_type": "Document"}, h=12.0, v=100.0))
ok(both == "Θέση κύλισης «Document»: κάθετα 100%, οριζόντια 12%", f"σύνοψη και οριζόντια: {both}")
ok(de.scroll_locator({"control_type": "List", "automation_id": "1"}) == "type:List and id:1",
   "εντοπιστής χωρίς όνομα: type + id")
ok(de.scroll_locator({"control_type": "Pane", "name": "Bob's list"})
   == 'type:Pane and name:"Bob\'s list"', "όνομα με απόστροφο σε διπλά εισαγωγικά")
ok(de.scroll_locator({"control_type": "List", "class_name": "SysListView32"})
   == "type:List and class:SysListView32", "λίστα χωρίς όνομα και id: type + class (όχι σκέτο type)")
ok(R._parse_locator(de.scroll_locator(LIST)) == [{"type": "List", "name": "Items View"}],
   "ο εντοπιστής του προχείρου διαβάζεται σωστά από τον αυτοματισμό")
pieces = de.split_pieces(drag)
ok(pieces and pieces[0]["events"][-1]["type"] == "scroll_pos", "το scroll_pos μπαίνει στο κομμάτι")

draft = R.draft_yaml("Downloads", de.to_draft_events(wheel_then_pos))
ok('- scroll_to: {"type:List and name:\'Items View\'": 37.5}' in draft,
   "πρόχειρο YAML: scroll_to με την ακριβή θέση")
ok("scroll: [" not in draft, "πρόχειρο YAML: χωρίς ροδέλα όταν υπάρχει ακριβής θέση")
draft2 = R.draft_yaml("Doc", [{"type": "scroll_to", "target": "type:Document", "h": 12.0,
                               "v": 100.0, "t": 1}])
ok('"type:Document": [12.0, 100.0]' in draft2, "πρόχειρο YAML: [οριζόντια, κάθετη]")


# ================================================ 2. αυτοματισμός: scroll_to
class ScrollPat:
    def __init__(self, el):
        self.el = el

    @property
    def CurrentVerticallyScrollable(self):
        return self.el.v_ok

    @property
    def CurrentHorizontallyScrollable(self):
        return self.el.h_ok

    @property
    def CurrentVerticalScrollPercent(self):
        if self.el.lag:                   # η λίστα φτάνει στη θέση λίγο αργότερα (WPF, Qt)
            self.el.lag -= 1
            return self.el.old_v
        return self.el.v if self.el.v_ok else -1

    @property
    def CurrentHorizontalScrollPercent(self):
        return self.el.h if self.el.h_ok else -1

    def SetScrollPercent(self, h, v):
        self.el.calls.append((h, v))
        if self.el.fail:
            raise OSError("E_INVALIDARG")
        self.el.old_v, self.el.lag = self.el.v, self.el.lag_reads
        if v != R.SCROLL_NO_CHANGE:
            self.el.v = self.el.snap(v)
        if h != R.SCROLL_NO_CHANGE:
            self.el.h = h


class ScrollList(El):
    """Λίστα που κυλάει. snap: πού σταματά πραγματικά (π.χ. σε ολόκληρες γραμμές)."""

    def __init__(self, name, rect, children=(), v_ok=True, h_ok=False, snap=lambda p: p,
                 fail=False, lag_reads=0):
        super().__init__("List", name, rect, children=children)
        self.v_ok, self.h_ok, self.snap = v_ok, h_ok, snap
        self.fail, self.lag_reads, self.lag, self.old_v = fail, lag_reads, 0, 0.0
        self.v, self.h, self.calls = 0.0, 0.0, []
        for c in self.children:
            c.parent = (lambda me: lambda: me)(self)

    @property
    def iface_scroll(self):
        return ScrollPat(self)


def make_app(**kw):
    W.__init__()
    global items, row
    row = El("ListItem", "report.pdf", (300, 120, 900, 140))
    items = ScrollList("Items View", (250, 100, 1180, 700), children=[row], **kw)
    W.main = Win("Downloads", [El("TreeItem", "Downloads", (10, 250, 200, 270)), items],
                 cls="CabinetWClass")


make_app()
bot = R.Robot("Downloads")
bot.reset_baseline()
bot.do({"scroll_to": {"type:List and name:'Items View'": 60.1}}, {})
ok(items.calls == [(R.SCROLL_NO_CHANGE, 60.1)] and items.v == 60.1,
   f"scroll_to 60.1: κάθετη θέση ακριβώς 60.1%, οριζόντια χωρίς αλλαγή ({items.calls})")
bot.do({"scroll_to": {"report.pdf": "${Θέση}"}}, {"Θέση": "25,5"})
ok(items.v == 25.5, "scroll_to σε γραμμή της λίστας: κυλά η λίστα· τιμή από το CSV με κόμμα")

make_app(h_ok=True)
bot = R.Robot("Downloads")
bot.do({"scroll_to": {"Items View": [10, 90]}}, {})
ok(items.calls[-1] == (10.0, 90.0), "scroll_to [οριζόντια, κάθετη]")

make_app(snap=lambda p: 50.0)
bot = R.Robot("Downloads")
ok(raises(lambda: bot.do({"scroll_to": {"Items View": 80}}, {}), R.AppError, "50.0% αντί για 80%"),
   "η λίστα δεν έφτασε στη θέση -> ΣΦΑΛΜΑ με την πραγματική θέση")
make_app(v_ok=False)
bot = R.Robot("Downloads")
ok(raises(lambda: bot.do({"scroll_to": {"Items View": 10}}, {}), R.AppError, "δεν κυλάει"),
   "λίστα χωρίς μπάρα κύλισης -> ΣΦΑΛΜΑ «δεν κυλάει»")
make_app()
bot = R.Robot("Downloads")
ok(raises(lambda: bot.do({"scroll_to": {"Items View": "${Θέση}"}}, {"Θέση": "πολύ"}),
          R.AppError, "0-100"), "τιμή από το CSV που δεν είναι ποσοστό -> ΣΦΑΛΜΑ")
ok(raises(lambda: bot.do({"scroll_to": {"Items View": [10, 90]}}, {}), R.AppError,
          "δεν κυλάει οριζόντια") and items.calls == [],
   "οριζόντια θέση σε λίστα που κυλάει μόνο κάθετα -> ΣΦΑΛΜΑ πριν από την κύλιση")
make_app(fail=True)
bot = R.Robot("Downloads")
ok(raises(lambda: bot.do({"scroll_to": {"Items View": 40}}, {}), R.AppError, "απέτυχε"),
   "η εφαρμογή αρνείται την κύλιση (COM) -> ΣΦΑΛΜΑ του αυτοματισμού, όχι κρασάρισμα")
make_app(lag_reads=3)
bot = R.Robot("Downloads")
bot.do({"scroll_to": {"Items View": 45}}, {})
ok(items.v == 45 and items.lag == 0, "λίστα που φτάνει στη θέση με καθυστέρηση: περιμένει, OK")

# ================================================ 3. έλεγχος μορφής (check)
errs = R._check_steps([{"scroll_to": {"Items View": 150}}, {"scroll_to": "Items View"},
                       {"scroll_to": {"Items View": [1, 2, 3]}},
                       {"scroll_to": {"Items View": "${Θέση}"}},
                       {"scroll_to": {"type:List and name:'Items View'": [None, 60.1]}}], {})
ok(len(errs) == 3 and "βήμα 1" in errs[0] and "βήμα 2" in errs[1] and "βήμα 3" in errs[2],
   f"check: λάθος ποσοστό / μορφή / πλήθος -> σφάλματα, ${{στήλη}} και [null, x] δεκτά: {errs}")


def write(name, text):
    with open(name, "w", encoding="utf-8") as f:
        f.write(text)


make_app()
write("s.yaml", 'app: "Downloads"\nsettings: {start_check: false}\nsteps:\n'
      '  - click: "Downloads"\n  - scroll_to: {"type:List and name:\'Items View\'": 60.1}\n')
write("s.csv", "Run\n1\n")
run_dir = R.run("s.yaml", "s.csv")
with open(os.path.join(run_dir, "results.csv"), encoding="utf-8-sig") as f:
    res = f.read()
ok(";OK;" in res and items.v == 60.1, "run: εγγραφή OK και η λίστα στο 60.1%")


# ================================================ 4. καταγραφέας (Worker) με ψεύτικο UIA (μόνο Windows)
class FakeUia:
    def __init__(self):
        self.pos, self.bar, self.focus = (None, 0.0), False, None
        self.list = {"name": "Items View", "control_type": "List", "automation_id": "",
                     "class_name": "", "rect": [250, 100, 1180, 700], "pid": 5, "fid": "L1"}

    def element_at(self, x, y):
        return None, {"name": "Position", "control_type": "Thumb", "pid": 5, "fid": "t",
                      "rect": [1170, 100, 1180, 700], "automation_id": "", "class_name": ""}

    def focused(self):
        return None, None

    def value(self, e, ct=""):
        return None

    def has_work_controls(self, hwnd):
        return False

    def in_scrollbar(self, x, y):
        return self.bar

    def scrollable_at(self, x, y):
        if self.pos is None:                   # τίποτα δεν κυλάει εκεί (ScrollPattern λείπει)
            return None, None, None
        return "L1", dict(self.list), self.pos

    def scroll_of(self, e):
        return self.pos

    def wake_chromium(self, hwnd):
        pass


class FakeSession:
    def __init__(self):
        self.q, self.lock, self.t0, self.own_pid = queue.Queue(), threading.Lock(), 999.0, 1
        self.events, self.apps = [], {}
        self.proc = types.SimpleNamespace(ask=lambda pid: None)

    def add(self, e, ts):
        e["t"] = round(ts - self.t0, 2)
        self.events.append(e)

    def status(self, event, **data):
        pass

    def error(self, text):
        self.events.append({"type": "error", "error": text})


def worker_tests():
    win = {"hwnd": 100, "title": "Downloads", "class": "CabinetWClass", "pid": 5, "owner": 0,
           "owner_class": "", "style": 0x00C00000, "rect": [0, 0, 1200, 800], "visible": True}
    du.window_props = lambda h: dict(win) if h == 100 else None
    du.exe_path = lambda pid: "C:\\Windows\\explorer.exe"
    du.process_started = lambda pid: 1.0
    du.main_window = lambda pid: 100
    du.root_of = lambda h: h
    du.win32gui = types.SimpleNamespace(GetWindowRect=lambda h: (0, 0, 1200, 800),
                                        GetWindowText=lambda h: "Downloads")
    s = FakeSession()
    w = du.Worker(s)
    w.uia = FakeUia()

    def settle():
        if w.scroll_watch:
            w.scroll_watch["due"] = min(w.scroll_watch["due"], 0)
        w.idle()

    def positions():
        return [e for e in s.events if e["type"] == "scroll_pos"]

    # ροδέλα: 3 στροφές -> μία θέση, όταν σταματήσει
    for i, v in enumerate((5.0, 10.0, 15.0)):
        w.uia.pos = (None, v)
        w.on_scroll(1001.0 + i * 0.05, {"x": 600, "y": 400, "dy": -1, "root": 100})
    ok(not positions() and w.scroll_watch, "κατά την κύλιση: η θέση δεν γράφεται ακόμα")
    settle()
    p = positions()
    ok(len(p) == 1 and p[0]["v"] == 15.0 and p[0]["h"] is None and p[0]["t"] == 2.1,
       f"ροδέλα: μία θέση 15% με την ώρα της τελευταίας στροφής: {p}")
    ok(p and p[0]["target"]["name"] == "Items View" and p[0]["rel"] == [600, 400],
       "θέση: ποια λίστα κύλισε και πού")

    # σύρσιμο της μπάρας: θέση μόνο όταν αφεθεί το κουμπί
    w.uia.bar, w.uia.pos = True, (None, 15.0)
    w.on_click(1003.0, {"x": 1175, "y": 280, "root": 100, "button": "left"})
    thumb = [e for e in s.events if e["type"] == "click"][-1]
    ok(thumb.get("scrollbar") is True, "κλικ στη μπάρα σημειώνεται (scrollbar)")
    w.uia.pos = (None, 60.1)
    w.idle()
    ok(len(positions()) == 1, "όσο κρατιέται πατημένο το ποντίκι: καμία θέση")
    w.on_release(1004.5, {"x": 1175, "y": 520})
    settle()
    p = positions()
    ok(len(p) == 2 and p[1]["v"] == 60.1 and p[1]["t"] == 5.5,
       f"σύρσιμο της μπάρας: θέση 60.1% με την ώρα που αφέθηκε: {p[-1]}")

    # κλικ στη μπάρα χωρίς μετακίνηση: τίποτα
    w.on_click(1006.0, {"x": 1175, "y": 520, "root": 100, "button": "left"})
    w.on_release(1006.1, {"x": 1175, "y": 520})
    settle()
    ok(len(positions()) == 2, "κλικ στη μπάρα που δεν μετακίνησε τη λίστα: καμία θέση")

    # ροδέλα και αμέσως κλικ: η θέση γράφεται ΠΡΙΝ από το κλικ (που μπορεί να αλλάξει τη λίστα)
    w.uia.bar, w.uia.pos = False, (None, 70.0)
    w.on_scroll(1007.0, {"x": 600, "y": 400, "dy": -1, "root": 100})
    w.on_click(1007.2, {"x": 80, "y": 254, "root": 100, "button": "left"})
    kinds = [e["type"] for e in s.events]
    ok(kinds[-2:] == ["scroll_pos", "click"] and positions()[-1]["v"] == 70.0,
       "ροδέλα και αμέσως κλικ: πρώτα η θέση, μετά το κλικ")

    # μπάρα που δεν ανήκει σε λίστα με ScrollPattern: το κλικ ΜΕΝΕΙ βήμα (δεν χάνεται)
    w.uia.bar, w.uia.pos = True, None
    w.on_click(1009.0, {"x": 1175, "y": 300, "root": 100, "button": "left"})
    last = [e for e in s.events if e["type"] == "click"][-1]
    ok("scrollbar" not in last and w.scroll_watch is None,
       "κλικ σε μπάρα χωρίς ScrollPattern: μένει κανονικό κλικ, όχι scrollbar")
    ok(not [e for e in s.events if e["type"] == "error"], "χωρίς σφάλματα στον Worker")

    # ο πραγματικός αναγνώστης θέσης: UIA δίνει «NotSupported» (αντικείμενο, όχι False)
    not_supported = object()

    class E:
        def __init__(self, vals):
            self.vals = vals

        def GetCurrentPropertyValue(self, pid):
            return self.vals.get(pid, not_supported)

    read = du.Uia.scroll_of
    ok(read(None, E({})) is None, "στοιχείο χωρίς ScrollPattern (NotSupported) -> δεν κυλάει")
    ok(read(None, E({du.UIA_SCROLL_V_OK: True, du.UIA_SCROLL_V_PCT: 60.123,
                     du.UIA_SCROLL_H_OK: False})) == (None, 60.1), "κάθετη θέση 60.1%")
    ok(read(None, E({du.UIA_SCROLL_V_OK: True, du.UIA_SCROLL_V_PCT: -1.0,
                     du.UIA_SCROLL_H_OK: False})) is None, "θέση -1 (NoScroll) -> δεν κυλάει")


if sys.platform == "win32" and du is not None:
    worker_tests()
else:
    ok(True, "Worker: παράλειψη (όχι Windows)")

failed = [m for c_, m in results if not c_]
print(f"\n{len(results) - len(failed)} πέρασαν, {len(failed)} απέτυχαν")
sys.exit(1 if failed else 0)
