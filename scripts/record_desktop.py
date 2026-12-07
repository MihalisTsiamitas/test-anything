"""Desktop recorder of test-anything (the «καταγραφέας»): records a task across ALL windows:
applications, File Explorer, taskbar, Start menu, Windows search and the Run box. No
screenshots: names and values come from the accessibility data of Windows (UI Automation and
WinEvents), the same data a screen reader uses.

Run it from the task folder (Claude starts it in the background):
  python record_desktop.py [--now] [--max-minutes 60] [--out FOLDER]

It starts armed. Home starts the recording and End stops it (Ctrl+Shift+F12 also stops).
Home and End themselves do not reach the applications. Ctrl/Shift/Alt+Home/End are normal keys.
A silent Windows notification (bottom right) says when it is ready, when Home started the
recording and when End stopped it.
It writes a new folder desktop_<date_time> inside FOLDER (default: current folder) with:
  status.jsonl              armed / started / app / stopped / error, one JSON line each
  desktop_recording.json    every event in order, with application and window
  desktop_summary.txt       the same as readable Greek lines
  pieces/NN_<app>/          one piece per application, in the format of `testanything.py record`:
                            recording.json + recording_draft.yaml (runs with `testanything.py run`)
Password fields are recorded as ***. Events in Claude's own window are not recorded.
"""
import argparse
import base64
import ctypes
import datetime
import json
import os
import queue
import re
import subprocess
import sys
import threading
import time
from ctypes import wintypes

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

try:
    import win32api
    import win32event
    import winerror
    from pynput import keyboard as pkb
    from pynput import mouse as pms
except ImportError as _e:
    sys.exit(f"ΔΕΝ ΕΤΡΕΞΕ: λείπει η βιβλιοθήκη «{getattr(_e, 'name', None) or _e}». "
             f"Εγκαταστήστε το {os.path.join(HERE, 'requirements.txt')}.")

import desktop_events as de  # noqa: E402
import desktop_uia as du  # noqa: E402

MUTEX_NAME = "Local\\test-anything-record-desktop"
SAVE_EVERY = 3.0                 # seconds between intermediate saves
HOVER_EVERY = 0.15               # seconds between two reads of the element under the mouse
MAX_ERRORS_KEPT = 50
VK_HOME, VK_END, VK_F12 = 0x24, 0x23, 0x7B
VK_CONTROL, VK_SHIFT, VK_MENU, VK_LWIN, VK_RWIN = 0x11, 0x10, 0x12, 0x5B, 0x5C
CONTROL_VKS = {VK_HOME: "home", VK_END: "end", VK_F12: "f12"}
WM_KEYDOWN, WM_KEYUP, WM_SYSKEYDOWN, WM_SYSKEYUP, WM_QUIT = 0x100, 0x101, 0x104, 0x105, 0x12
WINEVENT_OUTOFCONTEXT, WINEVENT_SKIPOWNPROCESS = 0x0000, 0x0002
WINEVENTPROC = ctypes.WINFUNCTYPE(None, wintypes.HANDLE, wintypes.DWORD, wintypes.HWND,
                                  wintypes.LONG, wintypes.LONG, wintypes.DWORD, wintypes.DWORD)
_user32 = ctypes.windll.user32
_user32.SetWinEventHook.restype = wintypes.HANDLE
_user32.SetWinEventHook.argtypes = [wintypes.DWORD, wintypes.DWORD, wintypes.HMODULE, WINEVENTPROC,
                                    wintypes.DWORD, wintypes.DWORD, wintypes.DWORD]
_user32.UnhookWinEvent.argtypes = [wintypes.HANDLE]
_user32.GetAncestor.restype = wintypes.HWND
_user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
_user32.WindowFromPoint.restype = wintypes.HWND
_user32.WindowFromPoint.argtypes = [wintypes.POINT]
_user32.GetForegroundWindow.restype = wintypes.HWND

MESSAGES = {
    "armed": "Ο καταγραφέας είναι έτοιμος. Πατήστε Home για να ξεκινήσει η καταγραφή "
             "και End για να σταματήσει.",
    "started": "Η καταγραφή ξεκίνησε. Κάντε την εργασία μία φορά κανονικά. Στο τέλος πατήστε End.",
    "time_limit": "Η καταγραφή σταμάτησε: πέρασε το όριο χρόνου.",
}

# ------------------------------------------------------------------ Windows notifications
# Silent toast (bottom right) at: ready, Home (start), End (stop), time limit. Shown by a
# hidden powershell.exe in a background thread, so the keyboard hook never waits for it, and a
# failure (old Windows, notifications off) never stops the recording.
TOASTS = {
    "armed": ("Καταγραφέας έτοιμος", "Πατήστε Home για να ξεκινήσει η καταγραφή και End για να σταματήσει."),
    "started": ("Ξεκίνησε η καταγραφή", "Κάντε την εργασία μία φορά κανονικά. Στο τέλος πατήστε End."),
    "stopping": ("Τέλος καταγραφής", "Η καταγραφή σταμάτησε. Γυρίστε στο Claude για τις τιμές."),
    "time_limit": ("Τέλος καταγραφής", "Η καταγραφή σταμάτησε: πέρασε το όριο χρόνου."),
}
TOAST_APP_ID = r"{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe"
TOAST_SECONDS = 15               # then it leaves the notification center too
TOAST_TIMEOUT = 20               # seconds for powershell.exe to show it
CREATE_NO_WINDOW = 0x08000000
_TOAST_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
[void][Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime]
$x = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent([Windows.UI.Notifications.ToastTemplateType]::ToastText02)
$t = $x.GetElementsByTagName('text')
[void]$t.Item(0).AppendChild($x.CreateTextNode($env:TA_TOAST_TITLE))
[void]$t.Item(1).AppendChild($x.CreateTextNode($env:TA_TOAST_TEXT))
$a = $x.CreateElement('audio')
$a.SetAttribute('silent', 'true')
[void]$x.SelectSingleNode('/toast').AppendChild($a)
$n = [Windows.UI.Notifications.ToastNotification]::new($x)
$n.ExpirationTime = [DateTimeOffset]::Now.AddSeconds([int]$env:TA_TOAST_SECONDS)
[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($env:TA_TOAST_APP).Show($n)
"""
_pending_toasts = []


def _powershell():
    return os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32",
                        "WindowsPowerShell", "v1.0", "powershell.exe")


def notify(title, text, runner=subprocess.run):
    """Show a silent Windows notification without blocking; returns the thread showing it.
    The texts travel as environment variables, so no quoting of the script is needed."""
    def show():
        env = dict(os.environ, TA_TOAST_TITLE=title, TA_TOAST_TEXT=text,
                   TA_TOAST_APP=TOAST_APP_ID, TA_TOAST_SECONDS=str(TOAST_SECONDS))
        encoded = base64.b64encode(_TOAST_SCRIPT.encode("utf-16-le")).decode("ascii")
        try:
            runner([_powershell(), "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
                   env=env, creationflags=CREATE_NO_WINDOW, stdin=subprocess.DEVNULL,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=TOAST_TIMEOUT)
        except Exception:
            pass                                  # a notification must never stop the recording
    thread = threading.Thread(target=show, name="notify", daemon=True)
    thread.start()
    _pending_toasts.append(thread)
    return thread


def wait_notifications(timeout=TOAST_TIMEOUT):
    """Before the process ends: let the last notification (End) reach the screen."""
    deadline = time.time() + timeout
    while _pending_toasts:
        _pending_toasts.pop().join(max(0.0, deadline - time.time()))


def held_mods():
    """Modifiers held right now (read inside the keyboard hook, before the key is handled)."""
    mods = set()
    for vk, name in ((VK_CONTROL, "ctrl"), (VK_SHIFT, "shift"), (VK_MENU, "alt"),
                     (VK_LWIN, "win"), (VK_RWIN, "win")):
        if win32api.GetAsyncKeyState(vk) & 0x8000:
            mods.add(name)
    return mods


def safe_name(text):
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", text).strip("_")[:40] or "app"


class Session:
    """One recording: hooks -> queue -> worker -> events -> files."""

    def __init__(self, out_dir, max_minutes):
        self.out, self.max_s = out_dir, max_minutes * 60
        self.q, self.lock = queue.Queue(), threading.Lock()
        self.controls, self.keys = de.Controls(), de.KeyTracker()
        self.recording, self.stop_evt = threading.Event(), threading.Event()
        self.t0, self.started_iso, self.stopped_iso = time.time(), None, None
        self.own_pid = os.getpid()
        self.events, self.apps, self.errors = [], {}, []
        self.excluded = {}
        self._last_hover, self._suppress_up, self._we_tid = 0.0, set(), None
        self._we_ready = threading.Event()
        self.worker = du.Worker(self)
        self.proc = du.ProcInfo(self.q)
        self.kl = pkb.Listener(on_press=self.on_press, on_release=self.on_release,
                               win32_event_filter=self.kb_filter)
        self.ml = pms.Listener(on_click=self.on_click, on_move=self.on_move,
                               on_scroll=self.on_scroll)

    # ---------------------------------------------------------------- output
    def status(self, event, **data):
        line = {"time": datetime.datetime.now().isoformat(timespec="milliseconds"),
                "event": event, **data}
        with open(os.path.join(self.out, "status.jsonl"), "a", encoding="utf-8") as f:
            f.write(json.dumps(line, ensure_ascii=False) + "\n")
        if event in TOASTS:
            notify(*TOASTS[event])
        msg = MESSAGES.get(event)
        if event == "app":
            msg = f"Καταγράφεται: {data.get('label')} «{data.get('title', '')}»"
        if msg:
            print(msg, flush=True)

    def error(self, text):
        with self.lock:
            if len(self.errors) >= MAX_ERRORS_KEPT:
                return
            self.errors.append({"t": round(time.time() - self.t0, 2), "error": text})
            first = len(self.errors) <= 3
        if first:
            self.status("error", error=text)

    def add(self, ev, ts):
        ev["t"] = round(ts - self.t0, 2)
        with self.lock:
            self.events.append(ev)

    def record(self):
        with self.lock:
            events = sorted((dict(e) for e in self.events), key=lambda e: e.get("t", 0))
            return {"tool": "record_desktop", "version": 1, "started": self.started_iso,
                    "stopped": self.stopped_iso, "apps": dict(self.apps), "events": events,
                    "errors": list(self.errors)}

    def save(self):
        path = os.path.join(self.out, "desktop_recording.json")
        with open(path + ".tmp", "w", encoding="utf-8") as f:
            json.dump(self.record(), f, ensure_ascii=False, indent=1)
        os.replace(path + ".tmp", path)

    # ---------------------------------------------------------------- start / stop
    def begin(self):
        """Home was pressed (or --now): from here on everything is recorded."""
        self.t0 = time.time()
        self.started_iso = datetime.datetime.now().isoformat(timespec="milliseconds")
        self.recording.set()
        self.status("started")
        fg = _user32.GetForegroundWindow()
        self.q.put(("we", self.t0, {"event": du.EVENT_SYSTEM_FOREGROUND, "hwnd": fg}))
        self.q.put(("we", self.t0, {"event": du.EVENT_OBJECT_FOCUS, "hwnd": fg}))

    def excluded_hwnd(self, hwnd):
        pid = du.pid_of(hwnd)
        if pid not in self.excluded:
            exe = os.path.basename(du.exe_path(pid)).lower()
            self.excluded[pid] = pid == self.own_pid or exe in du.EXCLUDED_EXES
        return self.excluded[pid]

    # ---------------------------------------------------------------- keyboard hook
    def kb_filter(self, msg, data):
        """Runs inside the keyboard hook, before the key reaches any application: Home starts,
        End stops, and those two presses are swallowed."""
        vk = data.vkCode
        if msg in (WM_KEYDOWN, WM_SYSKEYDOWN) and vk in CONTROL_VKS:
            act = self.controls.on_key(CONTROL_VKS[vk], held_mods() - {"win"})
            if act == "start":
                self.begin()
            elif act == "stop":
                self.stop_evt.set()
                notify(*TOASTS["stopping"])        # at once, not after the files are written
            if act in ("start", "stop"):
                self._suppress_up.add(vk)
                self.kl.suppress_event()
        elif msg in (WM_KEYUP, WM_SYSKEYUP) and vk in self._suppress_up:
            self._suppress_up.discard(vk)
            self.kl.suppress_event()
        return True

    @staticmethod
    def _key_parts(key):
        return getattr(key, "name", None), getattr(key, "char", None), getattr(key, "vk", None)

    def _put_key(self, result):
        if not result or not self.recording.is_set() or self.stop_evt.is_set():
            return
        kind, value = result
        fg = _user32.GetForegroundWindow()
        windows_key = kind == "key" and value.startswith("{VK_LWIN")    # Win+R etc.: not typing
        if not windows_key and (not fg or self.excluded_hwnd(fg)):      # in Claude's window
            return
        self.q.put((kind, time.time(), {"char" if kind == "char" else "keys": value, "fg": fg}))

    def on_press(self, key):
        self._put_key(self.keys.press(*self._key_parts(key)))

    def on_release(self, key):
        self._put_key(self.keys.release(self._key_parts(key)[0]))

    # ---------------------------------------------------------------- mouse hook
    @staticmethod
    def _root_at(x, y):
        return _user32.GetAncestor(_user32.WindowFromPoint(wintypes.POINT(int(x), int(y))),
                                   du.GA_ROOT)

    def on_click(self, x, y, button, pressed):
        if not self.recording.is_set() or self.stop_evt.is_set():
            return
        if not pressed:                  # release: a scrollbar drag ends here (position read then)
            self.q.put(("release", time.time(), {"x": int(x), "y": int(y)}))
            return
        root = self._root_at(x, y)
        if root and not self.excluded_hwnd(root):
            self.q.put(("click", time.time(), {"x": int(x), "y": int(y), "root": root,
                                               "button": getattr(button, "name", "left")}))

    def on_move(self, x, y):
        now = time.time()
        if self.recording.is_set() and now - self._last_hover >= HOVER_EVERY:
            self._last_hover = now
            self.q.put(("hover", now, {"x": int(x), "y": int(y)}))

    def on_scroll(self, x, y, dx, dy):
        if self.recording.is_set() and not self.stop_evt.is_set():
            root = self._root_at(x, y)
            if root and not self.excluded_hwnd(root):
                self.q.put(("scroll", time.time(), {"x": int(x), "y": int(y), "dy": dy,
                                                    "root": root}))

    # ---------------------------------------------------------------- window events (WinEvents)
    def _on_winevent(self, _hook, event, hwnd, id_obj, id_child, _thread, _ms):
        try:
            if not self.recording.is_set() or not hwnd:
                return
            if event in du.WINDOW_LEVEL_EVENTS:
                if id_obj != du.OBJID_WINDOW or id_child != 0:
                    return
                if (event != du.EVENT_OBJECT_DESTROY
                        and _user32.GetAncestor(hwnd, du.GA_ROOT) != hwnd):
                    return
            self.q.put(("we", time.time(), {"event": event, "hwnd": hwnd}))
        except Exception:
            pass

    def winevent_loop(self):
        self._we_tid = ctypes.windll.kernel32.GetCurrentThreadId()
        proc = WINEVENTPROC(self._on_winevent)
        hooks = [_user32.SetWinEventHook(e, e, None, proc, 0, 0,
                                         WINEVENT_OUTOFCONTEXT | WINEVENT_SKIPOWNPROCESS)
                 for e in du.WIN_EVENTS]
        self._we_ready.set()
        msg = wintypes.MSG()
        while _user32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
            _user32.TranslateMessage(ctypes.byref(msg))
            _user32.DispatchMessageW(ctypes.byref(msg))
        for h in hooks:
            if h:
                _user32.UnhookWinEvent(h)

    # ---------------------------------------------------------------- main
    def run(self, start_now=False):
        we = threading.Thread(target=self.winevent_loop, name="winevents", daemon=True)
        for t in (self.worker, self.proc, we):
            t.start()
        self._we_ready.wait(5)
        self.kl.start()
        self.ml.start()
        self.status("armed")
        if start_now and self.controls.on_key(de.START_KEY, set()) == "start":
            self.begin()
        armed_until = time.time() + self.max_s
        while not self.stop_evt.wait(SAVE_EVERY):
            if self.recording.is_set():
                self.save()
            limit = self.t0 + self.max_s if self.recording.is_set() else armed_until
            if time.time() >= limit:
                self.status("time_limit")
                break
        self.shutdown(we)
        return self.finish()

    def shutdown(self, we_thread):
        self.recording.clear()
        self.stopped_iso = datetime.datetime.now().isoformat(timespec="milliseconds")
        self.kl.stop()
        self.ml.stop()
        if self._we_tid:
            _user32.PostThreadMessageW(self._we_tid, WM_QUIT, 0, 0)
        we_thread.join(3)
        self.proc.stop()
        self.proc.join(5)                 # command lines still being read
        self.q.put(None)
        self.worker.join(15)

    def finish(self):
        """Write the recording, the readable summary and one piece per application."""
        self.save()
        rec = self.record()
        with open(os.path.join(self.out, "desktop_summary.txt"), "w", encoding="utf-8") as f:
            f.write("\n".join(de.summary_lines(rec)) + "\n")
        pieces = write_pieces(self.out, rec)
        self.status("stopped", events=len(rec["events"]), pieces=pieces, folder=self.out)
        print(f"Η καταγραφή σταμάτησε: {len(rec['events'])} συμβάντα, {len(pieces)} κομμάτια.\n"
              f"Φάκελος: {self.out}", flush=True)
        return 0


def write_pieces(out, rec):
    """pieces/NN_<app>/recording.json + recording_draft.yaml for each application piece."""
    try:
        import testanything
        draft_fn = testanything.draft_yaml
    except Exception as ex:                                  # pieces without drafts, still useful
        print(f"Χωρίς πρόχειρα YAML: {ex}", flush=True)
        draft_fn = None
    names = []
    for i, piece in enumerate(de.split_pieces(rec["events"]), 1):
        folder = os.path.join(out, "pieces", f"{i:02d}_{safe_name(piece['label'])}")
        os.makedirs(folder, exist_ok=True)
        title = de.piece_title(piece)
        with open(os.path.join(folder, "recording.json"), "w", encoding="utf-8") as f:
            json.dump({"app": title, "window": title, "recorded": rec.get("stopped"),
                       "started_by": piece.get("started"),
                       "events": de.to_draft_events(piece["events"])},
                      f, ensure_ascii=False, indent=1)
        if draft_fn:
            with open(os.path.join(folder, "recording_draft.yaml"), "w", encoding="utf-8") as f:
                f.write(de.piece_draft(piece, draft_fn))
        names.append(os.path.basename(folder))
    return names


def main(argv=None):
    ap = argparse.ArgumentParser(description="Καταγραφή εργασίας σε όλη την επιφάνεια εργασίας.")
    ap.add_argument("--now", action="store_true", help="ξεκινά αμέσως, χωρίς Home")
    ap.add_argument("--max-minutes", type=float, default=60, help="όριο χρόνου (προεπιλογή 60)")
    ap.add_argument("--out", default=".", help="φάκελος εργασίας (προεπιλογή: ο τρέχων)")
    args = ap.parse_args(argv)
    mutex = win32event.CreateMutex(None, False, MUTEX_NAME)
    if win32api.GetLastError() == winerror.ERROR_ALREADY_EXISTS:
        print("ΔΕΝ ΕΤΡΕΞΕ: τρέχει ήδη άλλη καταγραφή.", flush=True)
        return 2
    out = os.path.join(os.path.abspath(args.out),
                       f"desktop_{datetime.datetime.now():%Y%m%d_%H%M%S}")
    os.makedirs(out, exist_ok=True)
    try:
        return Session(out, args.max_minutes).run(start_now=args.now)
    finally:
        win32api.CloseHandle(mutex)
        wait_notifications()


if __name__ == "__main__":
    sys.exit(main())
