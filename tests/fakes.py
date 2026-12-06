"""Ψεύτικα «Windows» (παράθυρα, κουμπιά, πεδία, ποντίκι, πληκτρολόγιο) για τις δοκιμές λογικής του
testanything.py (Test Anything). Τρέχουν σε οποιονδήποτε υπολογιστή, χωρίς να ανοίξουν ή να πατήσουν τίποτα."""
import os
import re
import sys
import threading
import types

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
SCRIPTS = os.path.join(SKILL, "scripts")


class Rect:
    def __init__(self, l, t, r, b):
        self.left, self.top, self.right, self.bottom = l, t, r, b


class Info:
    def __init__(self, el):
        self._el = el

    @property
    def name(self):
        return self._el.name

    @property
    def control_type(self):
        return self._el.ctype

    @property
    def automation_id(self):
        return self._el.aid


class Value:
    def __init__(self, el):
        self._el = el

    @property
    def CurrentIsReadOnly(self):
        return self._el.readonly

    @property
    def CurrentValue(self):
        return self._el.value


class El:
    def __init__(self, ctype, name="", rect=(0, 0, 10, 10), aid="", enabled=True, visible=True,
                 readonly=False, children=(), cls="", on_click=None, maxlen=None, fmt=None,
                 on_tab=None, readable=True):
        self.ctype, self.name, self.r, self.aid = ctype, name, Rect(*rect), aid
        self.enabled, self.visible, self.readonly = enabled, visible, readonly
        self.children, self.cls, self.on_click = list(children), cls or ctype, on_click
        self.value, self.CurrentIsPassword = "", False
        self.maxlen, self.fmt, self.on_tab, self.readable = maxlen, fmt, on_tab, readable
        self.element_info = Info(self)

    def rectangle(self):
        return self.r

    def is_visible(self):
        return self.visible

    def is_enabled(self):
        return self.enabled

    def descendants(self, control_type=None, **kw):
        out = []
        for c in self.children:
            out.append(c)
            out.extend(c.descendants())
        return [e for e in out if control_type is None or e.ctype == control_type]

    @property
    def iface_value(self):
        if self.ctype not in ("Edit", "ComboBox", "Document") or not self.readable:
            raise AttributeError("no value pattern")
        return Value(self)

    def legacy_properties(self):
        raise AttributeError("no MSAA")

    def has_keyboard_focus(self):
        return W.focus is self

    def set_text(self, text):
        """Η εφαρμογή δέχεται κείμενο στο πεδίο (με όριο χαρακτήρων / μορφοποίηση)."""
        if self.maxlen:
            text = text[:self.maxlen]
        self.value = self.fmt(text) if self.fmt else text

    def class_name(self):
        return self.cls

    def draw_outline(self, colour="green", thickness=2, rect=None):
        W.outlines.append(self.name)

    def has_style(self, st):
        return self.readonly and st == 0x0800

    def window_text(self):
        return self.name

    def click_input(self, button="left", double=False, coords=None):
        W.clicks.append((self.name, button, double, coords))
        if not self.enabled:
            return                       # γκρίζο κουμπί: το κλικ δεν κάνει τίποτα
        if self.ctype in ("Edit", "ComboBox", "Document", "DataItem"):
            W.focus = self
        if self.on_click:
            self.on_click(self, button, double)

    def __repr__(self):
        return f"<{self.ctype} {self.name!r}>"


class Win(El):
    _next = 100

    def __init__(self, title, children=(), cls="#32770", ctype="Window", rect=(0, 0, 800, 600)):
        super().__init__(ctype, title, rect, children=children, cls=cls)
        Win._next += 1
        self.handle = Win._next
        self.open = True

    pid = 4242
    sticky = False                      # ξένο παράθυρο που δεν φεύγει από μπροστά

    def process_id(self):
        return self.pid

    def wrapper_object(self):
        return self

    def set_focus(self):
        """Φέρνει την εφαρμογή μπροστά: τα ξένα παράθυρα (εκτός από «κολλημένα») πάνε πίσω."""
        if self.pid == 4242:
            for w in list(W.popups):
                if w.pid != 4242 and not w.sticky:
                    W.popups.remove(w)

    def capture_as_image(self):
        raise RuntimeError("no screen")

    def menu_select(self, path):
        W.clicks.append(("menu", path, False, None))


class World:
    def __init__(self):
        self.main, self.popups, self.clicks, self.keys = None, [], [], []
        self.typed_into = []
        self.focus, self.clipboard = None, ""
        self.cursor, self.keys_down, self.outlines = (400, 300), set(), []

    def show(self, win, delay=0.0):
        """Ανοίγει παράθυρο πάνω από τα άλλα (μετά από delay δευτ.)."""
        def go():
            self.popups.insert(0, win)
        if delay:
            threading.Timer(delay, go).start()
        else:
            go()
        return win

    def close(self, win):
        win.open = False
        if win in self.popups:
            self.popups.remove(win)

    def by_handle(self, h):
        for w in [self.main] + self.popups:
            if w.handle == h:
                return w
        raise LookupError(h)

    def at(self, x, y):
        """Το βαθύτερο ορατό στοιχείο στο σημείο, στο πιο πάνω παράθυρο."""
        for w in self.popups + [self.main]:
            r = w.r
            if r.left <= x < r.right and r.top <= y < r.bottom:
                hits = [e for e in w.descendants() if e.visible
                        and e.r.left <= x < e.r.right and e.r.top <= y < e.r.bottom]
                if hits:
                    return min(hits, key=lambda e: (e.r.right - e.r.left) * (e.r.bottom - e.r.top))
                return w
        return None


W = World()


class _WinSpec:
    def __init__(self, h=None):
        self.h = h

    def wrapper_object(self):
        return W.main if self.h is None else W.by_handle(self.h)

    def __getattr__(self, name):          # όπως το pywinauto: προωθεί στο παράθυρο
        return getattr(self.wrapper_object(), name)


class Desktop:
    def __init__(self, backend="uia"):
        self.backend = backend

    def windows(self, process=None, visible_only=True):
        return [w for w in [W.main] + list(W.popups) if process is None or w.pid == process]

    def window(self, handle=None, **kw):
        return _WinSpec(handle)

    def from_point(self, x, y):
        return W.at(x, y)


class Application:
    def __init__(self, backend="uia"):
        pass

    def connect(self, **kw):
        return self

    def start(self, cmd):
        return self

    def window(self, **kw):
        return _WinSpec()

    def is_process_running(self):
        return True


def front():
    return W.popups[0] if W.popups else W.main


def send_keys(keys, pause=None, with_spaces=None):
    # «^{VK_V}» (συντόμευση με κωδικό πλήκτρου, ανεξάρτητη από διάταξη) = «^v» για τη ψεύτικη εφαρμογή
    keys = re.sub(r"\{VK_([A-Z0-9])\}", lambda m: m.group(1).lower(), keys) if isinstance(keys, str) else keys
    W.keys.append(keys)
    W.typed_into.append((front().pid, keys))
    if keys == "^v" and W.focus is not None:
        W.focus.set_text(W.clipboard)
    elif keys == "{TAB}" and W.focus is not None and W.focus.on_tab:
        W.focus.on_tab(W.focus)
    elif keys in ("{ESC}", "{ENTER}") and W.popups:
        W.close(W.popups[0])


def install():
    pw = types.ModuleType("pywinauto")
    pw.Application, pw.Desktop, pw.mouse = Application, Desktop, types.SimpleNamespace(
        scroll=lambda **k: W.keys.append(("scroll", k)))
    kb = types.ModuleType("pywinauto.keyboard")
    kb.send_keys = send_keys
    pc = types.ModuleType("pyperclip")
    pc.copy = lambda t: setattr(W, "clipboard", t)
    w32 = types.ModuleType("win32api")
    w32.GetCursorPos = lambda: W.cursor
    w32.GetAsyncKeyState = lambda vk: 0x8000 if vk in W.keys_down else 0
    w32.GetSystemMetrics = lambda i: {0: 1920, 1: 1080}.get(i, 0)
    g = types.ModuleType("win32gui")

    def window_at(p):
        for w in W.popups + [W.main]:
            if w.r.left <= p[0] < w.r.right and w.r.top <= p[1] < w.r.bottom:
                return w.handle
        return 0
    g.WindowFromPoint = window_at
    g.GetAncestor = lambda h, flag: h
    g.GetForegroundWindow = lambda: front().handle
    g.GetWindowText = lambda h: next((w.name for w in [W.main] + W.popups if w.handle == h), "")
    wp = types.ModuleType("win32process")

    def pid(h):
        for w in [W.main] + W.popups:
            if w.handle == h:
                return (1, w.pid)
        return (1, 0)
    wp.GetWindowThreadProcessId = pid

    class IUIA:
        iuia = types.SimpleNamespace(GetFocusedElement=lambda: W.focus)
    uw = types.ModuleType("pywinauto.controls.uiawrapper")
    uw.UIAWrapper = lambda x: x
    ud = types.ModuleType("pywinauto.uia_defines")
    ud.IUIA = IUIA
    ue = types.ModuleType("pywinauto.uia_element_info")
    ue.UIAElementInfo = lambda x: x
    sys.modules.update({"pywinauto": pw, "pywinauto.keyboard": kb, "pyperclip": pc,
                        "win32api": w32, "win32gui": g, "win32process": wp,
                        "pywinauto.controls": types.ModuleType("pywinauto.controls"),
                        "pywinauto.controls.uiawrapper": uw, "pywinauto.uia_defines": ud,
                        "pywinauto.uia_element_info": ue})
