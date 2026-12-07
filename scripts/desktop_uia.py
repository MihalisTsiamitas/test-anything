"""Windows side of the desktop recorder: reads windows, elements and field values from the
accessibility data of Windows (Win32 + UI Automation). No screenshots.

`Worker` turns the raw items of the hooks (clicks, keys, window events) into recorded events.
It runs in its own thread, because the hooks must return at once.
"""
import ctypes
import os
import queue
import threading
import time
from ctypes import wintypes

import comtypes
import comtypes.client
import pythoncom
import win32com.client
import win32con
import win32gui
import win32process

import desktop_events as de

# WinEvents (SetWinEventHook) the recorder listens to
EVENT_SYSTEM_FOREGROUND = 0x0003
EVENT_SYSTEM_MENUSTART, EVENT_SYSTEM_MENUEND = 0x0004, 0x0005
EVENT_SYSTEM_MENUPOPUPSTART, EVENT_SYSTEM_MENUPOPUPEND = 0x0006, 0x0007
EVENT_OBJECT_DESTROY, EVENT_OBJECT_SHOW, EVENT_OBJECT_HIDE = 0x8001, 0x8002, 0x8003
EVENT_OBJECT_FOCUS, EVENT_OBJECT_NAMECHANGE, EVENT_OBJECT_VALUECHANGE = 0x8005, 0x800C, 0x800E
WIN_EVENTS = (EVENT_SYSTEM_FOREGROUND, EVENT_SYSTEM_MENUSTART, EVENT_SYSTEM_MENUEND,
              EVENT_SYSTEM_MENUPOPUPSTART, EVENT_SYSTEM_MENUPOPUPEND, EVENT_OBJECT_DESTROY,
              EVENT_OBJECT_SHOW, EVENT_OBJECT_HIDE, EVENT_OBJECT_FOCUS, EVENT_OBJECT_NAMECHANGE,
              EVENT_OBJECT_VALUECHANGE)
WINDOW_LEVEL_EVENTS = {EVENT_OBJECT_DESTROY, EVENT_OBJECT_SHOW, EVENT_OBJECT_HIDE,
                       EVENT_OBJECT_NAMECHANGE}
OBJID_WINDOW, OBJID_CLIENT = 0, -4
GA_ROOT, GA_ROOTOWNER = 2, 3
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000

# UI Automation ids
UIA_CONTROL_TYPE_PROP, UIA_VALUE_PROP, UIA_LEGACY_VALUE_PROP = 30003, 30045, 30093
UIA_TEXT_PATTERN = 10014
# ScrollPattern properties: exact scroll position in % (-1 = cannot scroll that way)
UIA_SCROLL_H_PCT, UIA_SCROLL_V_PCT = 30053, 30055
UIA_SCROLL_H_OK, UIA_SCROLL_V_OK = 30057, 30058
TREE_SCOPE_DESCENDANTS = 4
CONTROL_TYPES = dict(enumerate((
    "Button", "Calendar", "CheckBox", "ComboBox", "Edit", "Hyperlink", "Image", "ListItem", "List",
    "Menu", "MenuBar", "MenuItem", "ProgressBar", "RadioButton", "ScrollBar", "Slider", "Spinner",
    "StatusBar", "Tab", "TabItem", "Text", "ToolBar", "ToolTip", "Tree", "TreeItem", "Custom",
    "Group", "Thumb", "DataGrid", "DataItem", "Document", "SplitButton", "Window", "Pane",
    "Header", "HeaderItem", "Table", "TitleBar", "Separator", "SemanticZoom", "AppBar"), 50000))
TYPE_IDS = {v: k for k, v in CONTROL_TYPES.items()}
CLICKABLE = {"Button", "MenuItem", "ListItem", "TreeItem", "TabItem", "Hyperlink", "CheckBox",
             "RadioButton", "SplitButton", "DataItem", "HeaderItem", "ComboBox"}
MENUISH = {"MenuItem", "ListItem", "TreeItem"}
WORK_TYPES = ("Edit", "ComboBox", "List", "Tree", "DataGrid", "Table", "Document")

MENU_CLASSES = {"#32768", "ComboLBox"}
IGNORE_CLASSES = {"tooltips_class32", "ToolTip", "IME", "MSCTFIME UI", "SysShadow",
                  "Xaml_WindowedPopupClass", "ForegroundStaging", "Shell_InputSwitchTopLevelWindow",
                  "Auto-Suggest Dropdown"}
EXCLUDED_EXES = {"claude.exe",       # the window where the user talks to Claude
                 "shellexperiencehost.exe"}  # Windows notifications (the recorder's own Home/End toasts)
MIN_WINDOW = 40                      # px: smaller windows are decoration, not work
MAIN_MIN_W, MAIN_MIN_H = 300, 200

HOVER_MAX_AGE, MENU_ITEM_MAX_AGE, HOVER_PX = 1.5, 1.5, 4
VALUE_IDLE = 0.3                     # read a field this long after its last change
QUEUE_BUSY = 20                      # skip hover reads while this many items wait
MESSAGE_REREAD = 0.4                 # a message window may fill in a moment after it appears
COMMIT_KEYS = ("{ENTER}", "{ESC}")   # may close the window or clear the field they are typed in
SCROLL_SETTLE = 0.6                  # read the scroll position this long after the last wheel turn
SCROLL_SETTLE_DRAG = 0.3             # ... or after the mouse is released from a scrollbar
SCROLL_PARENT_DEPTH = 8              # from the line under the mouse up to the list that scrolls
SCROLLBAR_PARTS = ("ScrollBar", "Thumb")
SHELL_CTX = {"app": de.SHELL_ID, "pid": 0, "hwnd": 0, "window_title": "", "window_kind": "main"}


# ------------------------------------------------------------------ Win32 helpers
def exe_path(pid):
    """Full path of a process's program, or "" (no admin rights needed)."""
    h = ctypes.windll.kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not h:
        return ""
    try:
        buf, size = ctypes.create_unicode_buffer(1024), wintypes.DWORD(1024)
        ok = ctypes.windll.kernel32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size))
        return buf.value if ok else ""
    finally:
        ctypes.windll.kernel32.CloseHandle(h)


def process_started(pid):
    """When a process started (seconds since 1970), or None."""
    h = ctypes.windll.kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not h:
        return None
    try:
        times = [wintypes.FILETIME() for _ in range(4)]
        if not ctypes.windll.kernel32.GetProcessTimes(h, *[ctypes.byref(t) for t in times]):
            return None
        ft = times[0]
        return ((ft.dwHighDateTime << 32) | ft.dwLowDateTime) / 1e7 - 11644473600
    finally:
        ctypes.windll.kernel32.CloseHandle(h)


def root_of(hwnd):
    return ctypes.windll.user32.GetAncestor(hwnd, GA_ROOT) or hwnd


def pid_of(hwnd):
    try:
        return win32process.GetWindowThreadProcessId(hwnd)[1]
    except Exception:
        return 0


def window_props(hwnd):
    """Facts of a top-level window from Win32, or None if it is gone."""
    try:
        if not win32gui.IsWindow(hwnd):
            return None
        owner = win32gui.GetWindow(hwnd, win32con.GW_OWNER)
        root_owner = ctypes.windll.user32.GetAncestor(hwnd, GA_ROOTOWNER)
        return {"hwnd": hwnd, "title": win32gui.GetWindowText(hwnd),
                "class": win32gui.GetClassName(hwnd), "pid": pid_of(hwnd), "owner": owner,
                "owner_class": win32gui.GetClassName(root_owner) if root_owner else "",
                "style": win32gui.GetWindowLong(hwnd, win32con.GWL_STYLE),
                "rect": list(win32gui.GetWindowRect(hwnd)),
                "visible": bool(win32gui.IsWindowVisible(hwnd))}
    except Exception:
        return None


def main_window(pid):
    """The largest visible, unowned, titled window of a process (its main window), or 0."""
    best = [0, 0]

    def check(hwnd, _):
        if (win32gui.IsWindowVisible(hwnd) and pid_of(hwnd) == pid and win32gui.GetWindowText(hwnd)
                and not win32gui.GetWindow(hwnd, win32con.GW_OWNER)):
            left, top, right, bottom = win32gui.GetWindowRect(hwnd)
            area = (right - left) * (bottom - top)
            if area > best[1]:
                best[:] = [hwnd, area]
        return True

    try:
        win32gui.EnumWindows(check, None)
    except Exception:
        pass
    return best[0]


# ------------------------------------------------------------------ UI Automation
class Uia:
    """UI Automation for the worker thread (created and used only there)."""

    def __init__(self):
        comtypes.client.GetModule("UIAutomationCore.dll")
        from comtypes.gen import UIAutomationClient as U
        self.U = U
        self.iuia = comtypes.client.CreateObject(U.CUIAutomation, interface=U.IUIAutomation)
        try:                                     # a hung application must not stop the recording
            i2 = self.iuia.QueryInterface(U.IUIAutomation2)
            i2.ConnectionTimeout, i2.TransactionTimeout = 2000, 2000
        except Exception:
            pass
        self.point = getattr(U, "tagPOINT", wintypes.POINT)
        self.walker = self.iuia.ControlViewWalker
        self.true = self.iuia.CreateTrueCondition()
        cond = None
        for name in WORK_TYPES:
            c = self.iuia.CreatePropertyCondition(UIA_CONTROL_TYPE_PROP, TYPE_IDS[name])
            cond = c if cond is None else self.iuia.CreateOrCondition(cond, c)
        self.work_cond = cond

    def info(self, e):
        """Name, type, id, position, process and password flag of an element, or None."""
        if not e:
            return None
        try:
            r = e.CurrentBoundingRectangle
            ct = CONTROL_TYPES.get(e.CurrentControlType, "Custom")
            # «Save As...\tCtrl+Shift+S» -> «Save As...»: the shortcut text is not part of the name
            d = {"name": (e.CurrentName or "").split("\t")[0].strip(), "control_type": ct,
                 "automation_id": e.CurrentAutomationId or "",
                 "class_name": e.CurrentClassName or "",
                 "rect": [r.left, r.top, r.right, r.bottom], "pid": e.CurrentProcessId,
                 "password": bool(e.CurrentIsPassword),
                 "fid": "-".join(str(n) for n in (e.GetRuntimeId() or ()))}
        except Exception:
            return None
        if ct in de.FIELD_TYPES:
            d["label"] = d["name"] or self._labeled_by(e)
        return d

    @staticmethod
    def _labeled_by(e):
        try:
            lab = e.CurrentLabeledBy
            return (lab.CurrentName or "").strip() if lab else ""
        except Exception:
            return ""

    def element_at(self, x, y):
        """(element, info) under a screen point. A text or icon inside a button counts as the
        button, so the name is the one a click step can find."""
        try:
            e = self.iuia.ElementFromPoint(self.point(x, y))
        except Exception:
            return None, None
        info = self.info(e)
        for _ in range(2):
            if not info or info["control_type"] not in ("Text", "Image", "Custom"):
                break
            try:
                parent = self.walker.GetParentElement(e)
            except Exception:
                break
            pinfo = self.info(parent)
            if not pinfo or pinfo["control_type"] not in CLICKABLE:
                break
            pinfo["name"] = pinfo["name"] or info["name"]
            e, info = parent, pinfo
        return e, info

    def focused(self):
        try:
            e = self.iuia.GetFocusedElement()
        except Exception:
            return None, None
        return e, self.info(e)

    def value(self, e, control_type=""):
        """Current text of a field (ValuePattern, then the older MSAA value; for long documents
        only the start). None if it cannot be read (field closed, no value)."""
        if not e:
            return None
        try:
            if control_type == "Document":
                pat = e.GetCurrentPattern(UIA_TEXT_PATTERN)
                if pat:
                    tp = pat.QueryInterface(self.U.IUIAutomationTextPattern)
                    return tp.DocumentRange.GetText(de.MAX_VALUE_CHARS + 1)
            v = e.GetCurrentPropertyValue(UIA_VALUE_PROP)
            if isinstance(v, str) and v:
                return v
            lv = e.GetCurrentPropertyValue(UIA_LEGACY_VALUE_PROP)
            if isinstance(lv, str) and lv:
                return lv
            return v if isinstance(v, str) else None
        except Exception:
            return None

    def scroll_of(self, e):
        """(horizontal %, vertical %) of an element that scrolls, None for a direction it cannot
        scroll in. None if the element does not scroll at all."""
        try:
            # "is True": without ScrollPattern UIA returns its NotSupported object, which is truthy
            h_ok = e.GetCurrentPropertyValue(UIA_SCROLL_H_OK) is True
            v_ok = e.GetCurrentPropertyValue(UIA_SCROLL_V_OK) is True
            if not (h_ok or v_ok):
                return None
            h = e.GetCurrentPropertyValue(UIA_SCROLL_H_PCT) if h_ok else None
            v = e.GetCurrentPropertyValue(UIA_SCROLL_V_PCT) if v_ok else None
        except Exception:
            return None
        pos = tuple(round(float(p), 1)
                    if isinstance(p, (int, float)) and not isinstance(p, bool) and p >= 0 else None
                    for p in (h, v))
        return None if pos == (None, None) else pos

    def scrollable_at(self, x, y):
        """(element, info, position) of what scrolls under a screen point: the list, not the line
        or the scrollbar thumb the mouse is on. (None, None, None) if nothing scrolls there."""
        try:
            e = self.iuia.ElementFromPoint(self.point(x, y))
        except Exception:
            return None, None, None
        for _ in range(SCROLL_PARENT_DEPTH):
            if not e:
                break
            pos = self.scroll_of(e)
            if pos is not None:
                return e, self.info(e), pos
            try:
                e = self.walker.GetParentElement(e)
            except Exception:
                break
        return None, None, None

    def in_scrollbar(self, x, y):
        """True if a screen point is on a scrollbar (thumb, arrows or track)."""
        try:
            e = self.iuia.ElementFromPoint(self.point(x, y))
        except Exception:
            return False
        for _ in range(3):
            if not e:
                return False
            try:
                if CONTROL_TYPES.get(e.CurrentControlType) in SCROLLBAR_PARTS:
                    return True
                e = self.walker.GetParentElement(e)
            except Exception:
                return False
        return False

    def has_work_controls(self, hwnd):
        """True if a window has fields, lists or tables (a form), False if only text and buttons."""
        try:
            e = self.iuia.ElementFromHandle(hwnd)
            return bool(e.FindFirst(TREE_SCOPE_DESCENDANTS, self.work_cond))
        except Exception:
            return False

    def popup_text(self, hwnd):
        """Text and button names of a message window."""
        texts, buttons = [], []
        try:
            arr = self.iuia.ElementFromHandle(hwnd).FindAll(TREE_SCOPE_DESCENDANTS, self.true)
            for i in range(min(arr.Length, 200)):
                info = self.info(arr.GetElement(i))
                if not info or not info["name"]:
                    continue
                if info["control_type"] in ("Text", "Document"):
                    texts.append(info["name"])
                elif info["control_type"] == "Button":
                    buttons.append(info["name"])
        except Exception:
            pass
        return " | ".join(dict.fromkeys(texts)), list(dict.fromkeys(buttons))

    def wake_chromium(self, hwnd):
        """Chromium/Electron applications (VS Code, Teams, Edge) build their accessibility data
        only after an assistive program asks for it. Asking once makes their names readable."""
        try:
            self.iuia.ElementFromHandle(hwnd).FindFirst(TREE_SCOPE_DESCENDANTS, self.true)
        except Exception:
            pass
        children = []
        try:
            win32gui.EnumChildWindows(hwnd, lambda h, _: children.append(h) or True, None)
        except Exception:
            pass
        for h in children:
            try:
                if win32gui.GetClassName(h) == "Chrome_RenderWidgetHostHWND":
                    self.iuia.ElementFromHandle(h).FindFirst(TREE_SCOPE_DESCENDANTS, self.true)
            except Exception:
                pass


# ------------------------------------------------------------------ command lines (WMI)
class ProcInfo(threading.Thread):
    """Command line of new processes (which file an application opened), from WMI."""

    def __init__(self, out_q):
        super().__init__(name="procinfo", daemon=True)
        self.inq, self.out_q = queue.Queue(), out_q

    def ask(self, pid):
        self.inq.put(pid)

    def stop(self):
        self.inq.put(None)

    def run(self):
        pythoncom.CoInitialize()
        try:
            wmi = win32com.client.GetObject("winmgmts:")
        except Exception:
            wmi = None
        while True:
            pid = self.inq.get()
            if pid is None:
                break
            if wmi is None:
                continue
            try:
                for r in wmi.ExecQuery("SELECT CommandLine, ParentProcessId FROM Win32_Process "
                                       f"WHERE ProcessId={int(pid)}"):
                    self.out_q.put(("proc", time.time(), {"pid": pid, "command_line": r.CommandLine,
                                                          "parent_pid": r.ParentProcessId}))
            except Exception:
                pass


# ------------------------------------------------------------------ worker
def public(info):
    """The part of an element's info that is stored in the recording."""
    keys = ("name", "label", "control_type", "automation_id", "class_name", "fid", "password")
    return {k: info[k] for k in keys if k in (info or {})}


def inside(rect, x, y):
    return bool(rect) and rect[0] <= x < rect[2] and rect[1] <= y < rect[3]


class Worker(threading.Thread):
    """Raw hook items -> recorded events (session.add), reading names and values with UIA."""

    def __init__(self, session):
        super().__init__(name="uia-worker", daemon=True)
        self.s, self.q = session, session.q
        self.uia = None
        self.windows, self.app_events, self.exes, self.woken = {}, {}, {}, set()
        self.buf, self.buf_t, self.buf_w = de.TextBuffer(), 0.0, None
        self.field = self.focus_info = self.hover = self.menu_item = None
        self.fg, self.later = None, []
        self.scroll_watch = None             # list being scrolled: its position is read when it stops
        self.handlers = {"click": self.on_click, "release": self.on_release,
                         "scroll": self.on_scroll, "hover": self.on_hover,
                         "key": self.on_key, "char": self.on_char, "we": self.on_winevent,
                         "proc": self.on_proc}

    def run(self):
        comtypes.CoInitializeEx(comtypes.COINIT_MULTITHREADED)
        try:
            self.uia = Uia()
        except Exception as ex:
            self.s.error(f"UI Automation: {ex}")
            return
        while True:
            try:
                item = self.q.get(timeout=0.1)
            except queue.Empty:
                self.idle()
                continue
            if item is None:
                break
            try:
                self.handlers[item[0]](item[1], item[2])
            except Exception as ex:
                self.s.error(f"{item[0]}: {ex}")
            if self.q.empty():
                self.idle()
        try:
            self.flush_scroll()
            self.flush_text()
            self.leave_field(time.time())
        except Exception as ex:
            self.s.error(f"finish: {ex}")

    def idle(self):
        f = self.field
        if f and f["dirty"] and time.time() - f["changed"] >= VALUE_IDLE:
            self.refresh_field()
        sw = self.scroll_watch
        if sw and time.time() >= sw["due"]:
            self.flush_scroll()
        now, due = time.time(), [x for x in self.later if x[0] <= time.time()]
        self.later = [x for x in self.later if x[0] > now]
        for _, fn in due:
            fn()

    # ---------------------------------------------------------------- windows and applications
    def exe(self, pid):
        if pid not in self.exes:
            path = exe_path(pid)
            self.exes[pid] = (path, os.path.basename(path).lower())
        return self.exes[pid]

    def excluded_pid(self, pid):
        return pid == self.s.own_pid or self.exe(pid)[1] in EXCLUDED_EXES

    def window(self, hwnd, ts=None):
        """Known facts of a top-level window; registered (application, kind) on first sight."""
        w = self.windows.get(hwnd)
        if w is not None or not hwnd:
            return w
        props = window_props(hwnd)
        if props is None:
            return None
        props["exe"], exe_name = self.exe(props["pid"])
        props["app"] = self.app_of(props, exe_name)
        props["kind"] = self.classify(hwnd, props)
        self.windows[hwnd] = props
        self.note_app(props, ts)
        return props

    def app_of(self, props, exe_name):
        if self.excluded_pid(props["pid"]):
            return "excluded"
        fg = self.windows.get(self.fg)
        if props["class"] in MENU_CLASSES and fg and fg["pid"] == props["pid"]:
            return fg["app"]                     # a menu belongs to the window that opened it
        return de.app_key(exe_name, props["pid"], props["class"], props["owner_class"])

    def classify(self, hwnd, props):
        """"main" (application window), "form" (dialog with fields), "message" or "menu"."""
        cls, style = props["class"], props["style"]
        width, height = props["rect"][2] - props["rect"][0], props["rect"][3] - props["rect"][1]
        caption = (style & win32con.WS_CAPTION) == win32con.WS_CAPTION
        popup = style & win32con.WS_POPUP and not caption
        if cls in MENU_CLASSES or (popup and not props["title"]):
            return "menu"                        # menu, dropdown, autocomplete list, flyout
        if not props["owner"] and (caption or (width >= MAIN_MIN_W and height >= MAIN_MIN_H)):
            return "main"
        if popup:
            return "menu"
        if not props["owner"]:
            return "main"
        return "form" if self.uia.has_work_controls(hwnd) else "message"

    def note_app(self, w, ts):
        app = w["app"]
        if app == "excluded" or app in self.s.apps:
            return
        self.s.apps[app] = {"exe": w["exe"], "pid": w["pid"], "label": de.app_label(app)}
        self.s.status("app", app=app, label=de.app_label(app), title=w["title"])
        started = process_started(w["pid"])
        if app == de.SHELL_ID or not started or started < self.s.t0 - 2:
            return
        ev = {"type": "app_started", "app": app, "pid": w["pid"], "exe": w["exe"],
              "exe_name": os.path.basename(w["exe"])}
        self.s.add(ev, ts or started)
        self.app_events[w["pid"]] = ev
        self.s.proc.ask(w["pid"])

    def ctx(self, w):
        return {"app": w["app"], "pid": w["pid"], "hwnd": w["hwnd"], "window_title": w["title"],
                "window_kind": w["kind"]}

    def rel(self, w, x, y):
        """Position relative to the application's main window (as `click: [x, y]` expects)."""
        main = w["hwnd"] if w["kind"] == "main" else main_window(w["pid"]) or w["hwnd"]
        try:
            left, top = win32gui.GetWindowRect(main)[:2]
        except Exception:
            left, top = w["rect"][:2]
        return [x - left, y - top]

    # ---------------------------------------------------------------- window events
    def on_winevent(self, ts, p):
        ev, hwnd = p["event"], p["hwnd"]
        if ev == EVENT_OBJECT_FOCUS:
            self.focus_changed(ts)
        elif ev == EVENT_OBJECT_VALUECHANGE:
            if self.field and pid_of(hwnd) == self.field["info"]["pid"]:
                self.mark_dirty()
        elif ev == EVENT_OBJECT_SHOW:
            self.window_shown(ts, hwnd)
        elif ev in (EVENT_OBJECT_HIDE, EVENT_OBJECT_DESTROY):
            self.window_gone(ts, hwnd, destroyed=ev == EVENT_OBJECT_DESTROY)
        elif ev == EVENT_SYSTEM_FOREGROUND:
            self.foreground(ts, hwnd)
        elif ev == EVENT_OBJECT_NAMECHANGE:
            self.title_changed(ts, hwnd)

    def window_shown(self, ts, hwnd):
        old = self.windows.get(hwnd)
        if old and old.get("announced") and not old.get("closed"):
            return
        if old:
            old.update(window_props(hwnd) or {}, closed=False)
        w = self.window(hwnd, ts)
        if (not w or w["app"] == "excluded" or w["class"] in IGNORE_CLASSES or not w["visible"]
                or w["kind"] == "menu" or w["rect"][2] - w["rect"][0] < MIN_WINDOW
                or w["rect"][3] - w["rect"][1] < MIN_WINDOW):
            return
        w["announced"] = True
        ev = {"type": "window_opened", "kind": w["kind"], "title": w["title"],
              "class": w["class"], **self.ctx(w)}
        w["opened_ev"] = ev
        if w["kind"] == "message":
            ev.update(zip(("text", "buttons"), self.uia.popup_text(hwnd)))
            self.later.append((time.time() + MESSAGE_REREAD, lambda: self.look_again(w)))
        self.s.add(ev, ts)

    def look_again(self, w):
        """A dialog may fill in a moment after it appears (Save As builds its fields late)."""
        if w["kind"] != "message":
            return
        if self.uia.has_work_controls(w["hwnd"]):
            self.as_form(w)
            return
        ev = w["opened_ev"]
        if not (ev.get("text") or ev.get("buttons")):
            text, buttons = self.uia.popup_text(w["hwnd"])
            with self.s.lock:                    # the session may be saving the events now
                ev.update(text=text, buttons=buttons)

    def as_form(self, w):
        """A window first seen as a message turned out to have fields: it is a form."""
        if w.get("kind") != "message":
            return
        w["kind"] = "form"
        ev = w.get("opened_ev")
        if ev:
            with self.s.lock:
                ev.update(kind="form", window_kind="form")
                ev.pop("text", None)
                ev.pop("buttons", None)

    def window_gone(self, ts, hwnd, destroyed):
        w = self.windows.get(hwnd)
        if not w:
            return
        if w.get("announced") and not w.get("closed"):
            w["closed"] = True
            self.s.add({"type": "window_closed", "title": w["title"], **self.ctx(w)}, ts)
        if destroyed:
            self.windows.pop(hwnd, None)

    def foreground(self, ts, hwnd):
        w = self.window(hwnd, ts)
        if not w or w["app"] == "excluded" or hwnd == self.fg:
            return
        self.fg = hwnd
        if w["class"].startswith("Chrome_WidgetWin") and hwnd not in self.woken:
            self.woken.add(hwnd)
            self.uia.wake_chromium(hwnd)
        if w["kind"] in ("main", "form") and w["app"] != de.SHELL_ID:
            self.s.add({"type": "window_activated", "title": w["title"], **self.ctx(w)}, ts)

    def title_changed(self, ts, hwnd):
        w = self.windows.get(hwnd)
        if not w or w["kind"] not in ("main", "form") or w["app"] == "excluded":
            return
        try:
            title = win32gui.GetWindowText(hwnd)
        except Exception:
            return
        if title and title != w["title"]:
            w["title"] = title
            self.s.add({"type": "title_changed", "title": title, **self.ctx(w)}, ts)

    # ---------------------------------------------------------------- fields and typed text
    def focus_changed(self, ts):
        e, info = self.uia.focused()
        if info is None:
            return
        if self.excluded_pid(info["pid"]):
            self.leave_field(ts)
            self.focus_info = None
            return
        if self.field and self.field["fid"] == info["fid"]:
            return
        self.leave_field(ts)
        self.focus_info = info
        if info["control_type"] in MENUISH and info["name"]:
            self.menu_item = (ts, info)
        if info["control_type"] in de.FIELD_TYPES:
            val = self.uia.value(e, info["control_type"])
            win = self.window(ctypes.windll.user32.GetForegroundWindow(), ts)
            if win and info["control_type"] != "Document":
                self.as_form(win)                # a field has the focus: not a plain message
            self.field = {"elem": e, "info": info, "fid": info["fid"], "initial": val,
                          "last": val, "dirty": False, "changed": 0.0, "committed": False,
                          "win": win}

    def mark_dirty(self):
        if self.field:
            self.field.update(dirty=True, changed=time.time(), committed=False)

    def refresh_field(self, keep=False):
        """Read the field now. keep=True (Enter, Esc): the key may already have closed the
        window or cleared the field, so an empty read does not replace the value seen before."""
        f = self.field
        if not f:
            return
        v = self.uia.value(f["elem"], f["info"]["control_type"])
        if v is not None and (v or not keep or not f["last"]):
            f["last"] = v
        f["dirty"] = False

    def leave_field(self, ts):
        """Focus left a field: record its final value if it changed (typed, pasted, picked)."""
        self.flush_text()
        f, self.field = self.field, None
        if not f or not f.get("win"):
            return
        final = self.uia.value(f["elem"], f["info"]["control_type"])
        if final is None or (f["committed"] and not final):
            final = f["last"]                    # closed or cleared by Enter/Esc
        if final is None or final == f["initial"]:
            return
        pwd = f["info"].get("password")
        self.s.add({"type": "field_value", "field": public(f["info"]),
                    "value": de.clip_value(final, pwd), "before": de.clip_value(f["initial"], pwd),
                    **self.ctx(f["win"])}, ts)

    def flush_text(self):
        r = self.buf.flush()
        if r and self.buf_w:
            self.s.add({"type": "text", **r, **self.ctx(self.buf_w)}, self.buf_t)

    def on_char(self, ts, p):
        self.flush_scroll()
        w = self.window(p["fg"], ts)
        if not w or w["app"] == "excluded":
            return
        if not self.buf.chars:              # new text: read the focus now (a password field that
            self.focus_changed(ts)          # just got the focus must be known before its 1st char)
            self.buf_t, self.buf_w = ts, w
        src = self.field["info"] if self.field else (self.focus_info or {})
        self.buf.add(p["char"], public(src))
        self.mark_dirty()

    def on_key(self, ts, p):
        self.flush_scroll()
        keys = p["keys"]
        if keys.startswith("{VK_LWIN"):          # Win+R, Win+E, Start: Windows itself, whatever
            self.flush_text()                    # window is in front (even Claude's)
            self.s.add({"type": "key", "keys": keys, "fid": None, **SHELL_CTX}, ts)
            return
        w = self.window(p["fg"], ts)
        if not w or w["app"] == "excluded":
            return
        if keys == "{BACKSPACE}" and self.buf.backspace():
            self.mark_dirty()
            return
        commit = keys in COMMIT_KEYS
        if commit or keys == "{TAB}" or keys.startswith("^"):
            self.refresh_field(keep=commit)
        self.flush_text()
        fid = (self.field or {}).get("fid") or (self.focus_info or {}).get("fid")
        self.s.add({"type": "key", "keys": keys, "fid": fid, **self.ctx(w)}, ts)
        if commit and self.field:
            self.field["committed"] = True
        else:
            self.mark_dirty()

    # ---------------------------------------------------------------- mouse
    def on_hover(self, ts, p):
        if self.q.qsize() > QUEUE_BUSY:
            return
        _, info = self.uia.element_at(p["x"], p["y"])
        if info:
            self.hover = (ts, p["x"], p["y"], info)
            if info["control_type"] in MENUISH and info["name"]:
                self.menu_item = (ts, info)

    def element_for_click(self, ts, x, y, w):
        """The element clicked and where its name came from: "live" (read now), "hover" (read
        while the mouse was on it) or "menu" (menu item that had the focus, menu now closed)."""
        _, info = self.uia.element_at(x, y)
        live = info and info["name"] and info["pid"] == w["pid"]
        menu_gone = w["kind"] == "menu" and info and info["control_type"] not in MENUISH
        if live and not menu_gone:               # menu_gone: what is under the mouse now is
            return info, "live"                  # the window below a menu that already closed
        h = self.hover
        if (h and ts - h[0] <= HOVER_MAX_AGE and h[3]["name"] and h[3]["pid"] == w["pid"]
                and ((abs(h[1] - x) <= HOVER_PX and abs(h[2] - y) <= HOVER_PX)
                     or (h[3]["control_type"] in CLICKABLE and inside(h[3]["rect"], x, y)))):
            return h[3], "hover"
        m = self.menu_item
        if m and ts - m[0] <= MENU_ITEM_MAX_AGE and inside(m[1]["rect"], x, y):
            return m[1], "menu"
        return info, "live"

    def on_click(self, ts, p):
        self.flush_scroll()                      # before this click can change the list
        self.refresh_field()
        self.flush_text()
        w = self.window(p["root"], ts)
        if not w or w["app"] == "excluded":
            return
        x, y = p["x"], p["y"]
        info, source = self.element_for_click(ts, x, y, w)
        ev = {"type": "click", "button": p["button"], "x": x, "y": y, "rel": self.rel(w, x, y),
              "source": source, **self.ctx(w)}
        if p["button"] == "left" and self.uia.in_scrollbar(x, y) \
                and self.watch_scroll(ts, x, y, w, wheel=False):
            ev["scrollbar"] = True               # drag or click on a scrollbar: the position the
                                                 # list has at the release is what counts
        if source == "menu" or (info and info["control_type"] == "MenuItem"
                                and w["kind"] == "menu"):
            ev["window_kind"] = "menu"
        if info:
            ev.update({k: info[k] for k in ("name", "control_type", "automation_id", "class_name",
                                            "rect") if k in info})
            if info.get("label"):
                ev["label"] = info["label"]
        self.s.add(ev, ts)
        if w["class"].startswith("Chrome_WidgetWin") and w["hwnd"] not in self.woken:
            self.woken.add(w["hwnd"])
            self.uia.wake_chromium(w["hwnd"])

    def on_scroll(self, ts, p):
        w = self.window(root_of(p["root"]), ts)
        if not w or w["app"] == "excluded":
            return
        self.flush_text()
        self.s.add({"type": "scroll", "x": p["x"], "y": p["y"],
                    "rel": self.rel(w, p["x"], p["y"]), "steps": int(p["dy"]), **self.ctx(w)}, ts)
        self.watch_scroll(ts, p["x"], p["y"], w, wheel=True)

    def on_release(self, ts, p):
        """Mouse button up: a scrollbar drag ends here, so its position is read a moment later."""
        sw = self.scroll_watch
        if sw and not sw["wheel"] and sw["due"] == float("inf"):
            sw["ts"], sw["due"] = ts, time.time() + SCROLL_SETTLE_DRAG

    def watch_scroll(self, ts, x, y, w, wheel):
        """Start (or extend) watching the list under (x, y). Its exact position (%) is recorded
        when the scrolling stops: SCROLL_SETTLE after the last wheel turn, a moment after the mouse
        is released from a scrollbar, or at the next click or key. True if a list is watched."""
        sw = self.scroll_watch
        if sw and wheel and sw["wheel"] and inside(sw["info"]["rect"], x, y):
            sw["ts"], sw["due"] = ts, time.time() + SCROLL_SETTLE
            return True
        self.flush_scroll()
        el, info, pos = self.uia.scrollable_at(x, y)
        if info is None:
            return False
        due = time.time() + SCROLL_SETTLE if wheel else float("inf")   # drag: wait for release
        self.scroll_watch = {"el": el, "info": info, "start": pos, "wheel": wheel, "ts": ts,
                             "due": due, "x": x, "y": y, "w": w}
        return True

    def flush_scroll(self):
        """Record where the watched list stopped. A scrollbar click that did not move it is not
        recorded (the wheel always is: the first turn may have moved it before it was read)."""
        sw, self.scroll_watch = self.scroll_watch, None
        if not sw:
            return
        pos = self.uia.scroll_of(sw["el"])
        if pos is None or (not sw["wheel"] and pos == sw["start"]):
            return
        info, w = sw["info"], sw["w"]
        target = {k: info.get(k, "") for k in ("name", "control_type", "automation_id",
                                               "class_name")}
        self.s.add({"type": "scroll_pos", "target": target, "h": pos[0], "v": pos[1],
                    "x": sw["x"], "y": sw["y"], "rel": self.rel(w, sw["x"], sw["y"]),
                    **self.ctx(w)}, sw["ts"])

    def on_proc(self, ts, p):
        ev = self.app_events.get(p["pid"])
        if ev:
            with self.s.lock:
                ev["command_line"] = p.get("command_line")
                ev["parent_pid"] = p.get("parent_pid")
