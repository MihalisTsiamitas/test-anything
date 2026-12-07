"""Pure logic of the desktop recorder (record_desktop.py). No Windows calls here, so every part
can be tested on any computer.

Covers: the start/stop keys (Home / End), key presses -> recorded keys, the typed-text buffer,
which application an event belongs to, splitting a recording into one piece per application,
the draft steps of each piece and the readable summary for the user.
"""
import datetime
import json
import re

START_KEY, STOP_KEY = "home", "end"

SPECIAL_KEYS = {"tab": "{TAB}", "enter": "{ENTER}", "esc": "{ESC}", "backspace": "{BACKSPACE}",
                "delete": "{DELETE}", "up": "{UP}", "down": "{DOWN}", "left": "{LEFT}",
                "right": "{RIGHT}", "home": "{HOME}", "end": "{END}", "page_up": "{PGUP}",
                "page_down": "{PGDN}", "insert": "{INSERT}", "space": "{SPACE}",
                "caps_lock": "{CAPSLOCK}", "print_screen": "{PRTSC}", "menu": "{APPS}",
                **{f"f{n}": f"{{F{n}}}" for n in range(1, 25)}}
MODIFIERS = {"ctrl": "ctrl", "ctrl_l": "ctrl", "ctrl_r": "ctrl", "shift": "shift",
             "shift_l": "shift", "shift_r": "shift", "alt": "alt", "alt_l": "alt", "alt_r": "alt",
             "alt_gr": "altgr", "cmd": "win", "cmd_l": "win", "cmd_r": "win"}
# A modifier pressed and released alone does something: Win opens Start, Alt selects the menu bar.
LONE_MODIFIER_KEYS = {"win": "{VK_LWIN}", "alt": "{VK_MENU}"}
EDITING_KEYS = {"{LEFT}", "{RIGHT}", "{HOME}", "{END}", "{BACKSPACE}", "{DELETE}",
                "+{LEFT}", "+{RIGHT}", "+{HOME}", "+{END}", "^a"}

# Windows shell: desktop, taskbar, Start menu, search, Run box. Its steps show how an
# application was opened; the draft of that application opens it with `start:` instead.
SHELL_EXES = {"searchhost.exe", "searchapp.exe", "startmenuexperiencehost.exe",
              "shellexperiencehost.exe", "textinputhost.exe", "searchui.exe"}
EXPLORER_APP_CLASSES = {"CabinetWClass", "ExploreWClass"}
SHELL_ID, EXPLORER_ID = "shell", "explorer"
WIN_COMBO = re.compile(r"\{VK_LWIN down\}(.+)\{VK_LWIN up\}")
APP_LABELS = {SHELL_ID: "Windows", EXPLORER_ID: "File Explorer"}

FIELD_TYPES = {"Edit", "ComboBox", "Document", "Spinner", "DataItem"}
MASK = "***"
MAX_VALUE_CHARS = 2000


class Controls:
    """Start and stop keys. Armed: Home starts. Recording: Home and End with Ctrl/Shift/Alt are
    normal keys, plain End stops. Ctrl+Shift+F12 always stops (emergency, as in the old recorder)."""

    def __init__(self):
        self.state = "armed"

    def on_key(self, name, mods):
        """Returns "start", "stop", "record" (a normal key to record) or "ignore"."""
        if self.state == "stopped":
            return "ignore"
        if name == "f12" and {"ctrl", "shift"} <= set(mods):
            self.state = "stopped"
            return "stop"
        if self.state == "armed":
            if name == START_KEY and not mods:
                self.state = "recording"
                return "start"
            return "ignore"
        if name == STOP_KEY and not mods:
            self.state = "stopped"
            return "stop"
        return "record"


class KeyTracker:
    """Key presses -> ("char", text) or ("key", pywinauto keys), with the held modifiers."""

    def __init__(self):
        self.mods = set()
        self._lone = None           # modifier pressed with no other key since

    def press(self, name, char=None, vk=None):
        mod = MODIFIERS.get(name or "")
        if mod:
            self._lone = mod if not self.mods - {mod} else None
            self.mods.add(mod)
            return None
        self._lone = None
        return key_event(name, char, vk, self.mods)

    def release(self, name):
        mod = MODIFIERS.get(name or "")
        if not mod:
            return None
        self.mods.discard(mod)
        lone, self._lone = self._lone, None
        if lone == mod and mod in LONE_MODIFIER_KEYS:
            return ("key", LONE_MODIFIER_KEYS[mod])
        return None


def key_event(name, char, vk, mods):
    """One key press with the held modifiers -> ("char", c), ("key", keys) or None."""
    mods = set(mods)
    if "altgr" in mods:                         # AltGr (= Ctrl+Alt) types a character
        return ("char", char) if char and char.isprintable() else None
    prefix = ("^" if "ctrl" in mods else "") + ("%" if "alt" in mods else "")
    shift = "+" if "shift" in mods else ""
    inner = None
    if name in SPECIAL_KEYS:
        if name == "space" and not prefix and "win" not in mods:
            return ("char", " ")
        inner = prefix + shift + SPECIAL_KEYS[name]
    elif prefix or "win" in mods:
        if vk and (0x30 <= vk <= 0x39 or 0x41 <= vk <= 0x5A):
            inner = prefix + shift + chr(vk).lower()
    elif char and char.isprintable():
        return ("char", char)
    if inner is None:
        return None
    if "win" in mods:
        inner = "{VK_LWIN down}" + inner + "{VK_LWIN up}"
    return ("key", inner)


class TextBuffer:
    """Characters typed into one field, until another action happens."""

    def __init__(self):
        self.chars, self.field = [], None

    def add(self, char, field):
        if not self.chars:
            self.field = field
        self.chars.append(char)

    def backspace(self):
        """True if the Backspace only removed a character typed just before."""
        if self.chars:
            self.chars.pop()
            return True
        return False

    def flush(self):
        """The text typed so far (masked in a password field) and its field, or None."""
        if not self.chars:
            self.field = None
            return None
        field = self.field or {}
        text = MASK if field.get("password") else "".join(self.chars)
        self.chars, self.field = [], None
        return {"text": text, "field": field}


def clip_value(value, password=False):
    """A field value as stored: masked for passwords, shortened when very long."""
    if value is None:
        return None
    if password:
        return MASK
    value = str(value)
    return value if len(value) <= MAX_VALUE_CHARS else value[:MAX_VALUE_CHARS] + "…"


def app_key(exe, pid, cls, owner_cls=""):
    """Which application a window belongs to: "shell", "explorer" or "<exe>#<pid>"."""
    exe = (exe or "").lower()
    if exe in SHELL_EXES:
        return SHELL_ID
    if exe == "explorer.exe":
        if cls in EXPLORER_APP_CLASSES or owner_cls in EXPLORER_APP_CLASSES:
            return EXPLORER_ID
        return SHELL_ID
    stem = exe[:-4] if exe.endswith(".exe") else exe or "app"
    return f"{stem}#{pid}"


def app_label(key):
    return APP_LABELS.get(key, key.split("#")[0])


def stable_title(title):
    """The part of a window title that stays the same between runs: «55.txt - Visual Studio
    Code» -> «Visual Studio Code», «*Untitled - Notepad» -> «Notepad». The connection searches
    for windows whose title contains it."""
    title = (title or "").strip().lstrip("*").strip()
    if " - " in title:
        return title.rsplit(" - ", 1)[1].strip()
    return title


def merge_double_clicks(events, max_gap=0.5, max_px=4):
    """Two quick left clicks at the same place -> one event with "double": True."""
    out, i = [], 0
    while i < len(events):
        ev = events[i]
        nxt = events[i + 1] if i + 1 < len(events) else {}
        if (ev.get("type") == "click" == nxt.get("type") and ev.get("button") == "left"
                == nxt.get("button") and abs(ev.get("x", 0) - nxt.get("x", 0)) <= max_px
                and abs(ev.get("y", 0) - nxt.get("y", 0)) <= max_px
                and 0 <= nxt.get("t", 0) - ev.get("t", 0) <= max_gap):
            out.append({**ev, "double": True})
            i += 2
            continue
        out.append(ev)
        i += 1
    return out


# ------------------------------------------------------------------ pieces (one per application)
PIECE_TYPES = {"click", "key", "text", "field_value", "scroll", "scroll_pos", "window_opened",
               "window_closed"}


def split_pieces(events):
    """Consecutive actions in the same application -> one piece. Actions in the Windows shell
    (search, Start, taskbar, Run box) go to the next piece as "via": how it was opened."""
    pieces, via, started = [], [], {}
    for ev in events:
        if ev.get("type") == "app_started":
            started[ev.get("app")] = ev
            continue
        if ev.get("type") not in PIECE_TYPES or not ev.get("app"):
            continue
        if ev["app"] == SHELL_ID:
            via.append(ev)
            continue
        if not pieces or pieces[-1]["app"] != ev["app"]:
            pieces.append({"app": ev["app"], "label": app_label(ev["app"]), "events": [],
                           "via": via, "started": started.pop(ev["app"], None)})
            via = []
        pieces[-1]["events"].append(ev)
    if via:
        pieces.append({"app": SHELL_ID, "label": app_label(SHELL_ID), "events": via, "via": [],
                       "started": None})
    return pieces


def _field_finals(events):
    """Field id -> final value, from the field_value events of a piece."""
    return {ev["field"].get("fid"): ev.get("value") for ev in events
            if ev.get("type") == "field_value" and (ev.get("field") or {}).get("fid")}


def _draft_click(ev, kind_key="window_kind"):
    rel = ev.get("rel") or [ev.get("x"), ev.get("y")]
    return {"type": "click", "button": f"Button.{ev.get('button', 'left')}",
            "window": ev.get(kind_key, "main"), "hwnd": ev.get("hwnd"),
            "in_popup": ev.get(kind_key) == "message", "x": rel[0], "y": rel[1],
            "name": ev.get("name", ""), "control_type": ev.get("control_type", ""),
            "automation_id": ev.get("automation_id", ""), "label": ev.get("label", ""),
            "t": ev.get("t", 0)}


def _loc_value(v):
    """A locator value in quotes when it has spaces or symbols (as testanything reads it)."""
    v = str(v)
    if not re.search(r"\s|[>'\"]", v):
        return v
    return f'"{v}"' if "'" in v else f"'{v}'"


def scroll_locator(target):
    """How a step finds the element that scrolls: its type and name, else its type and id, else
    its type and window class (an unnamed list must not match the first list of the window)."""
    ct, name = target.get("control_type") or "", (target.get("name") or "").strip()
    aid = (target.get("automation_id") or "").strip()
    cls = (target.get("class_name") or "").strip()
    parts = [f"type:{ct}"] if ct else []
    if name:
        parts.append(f"name:{_loc_value(name)}")
    elif aid:
        parts.append(f"id:{_loc_value(aid)}")
    elif cls:
        parts.append(f"class:{_loc_value(cls)}")
    return " and ".join(parts) or "type:List"


def _draft_text(text, fld, t):
    return {"type": "text", "text": text, "t": t,
            "field": {"label": fld.get("label", ""), "password": fld.get("password")}}


def _draft_window(ev):
    if ev.get("kind") == "message":
        return {"type": "popup", "title": ev.get("title", ""), "text": ev.get("text", ""),
                "buttons": ev.get("buttons", []), "t": ev.get("t", 0)}
    if ev.get("kind") in ("form", "menu"):
        return {"type": "window", "kind": ev["kind"], "title": ev.get("title", ""),
                "hwnd": ev.get("hwnd"), "t": ev.get("t", 0)}
    return None


def to_draft_events(events):
    """Events of one piece -> the format of testanything.draft_yaml (window-relative positions).
    A field with a final value is filled with that value: what autocomplete, paste or editing
    keys changed is then already in it, so those editing keys are dropped."""
    finals, used, out = _field_finals(events), set(), []
    for ev in events:
        typ, fld = ev.get("type"), ev.get("field") or {}
        fid = fld.get("fid") if fld.get("control_type") != "Document" else None
        item = None
        if typ == "click":
            # a click/drag on a scrollbar is replayed as its exact position (scroll_pos), never by
            # clicking the thumb by name
            item = None if ev.get("scrollbar") else _draft_click(ev)
        elif typ == "text":
            item = _draft_text(finals[fid] if fid in finals else ev.get("text", ""), fld,
                               ev.get("t", 0))
            if fid in finals:
                used.add(fid)
        elif typ == "field_value" and fid and fid not in used and fld.get("label"):
            used.add(fid)
            item = _draft_text(ev.get("value", ""), fld, ev.get("t", 0))
        elif typ == "key" and not (ev.get("keys") in EDITING_KEYS and ev.get("fid") in finals):
            item = {"type": "key", "keys": ev.get("keys", ""), "t": ev.get("t", 0)}
        elif typ == "scroll":
            rel = ev.get("rel") or [ev.get("x"), ev.get("y")]
            item = {"type": "scroll", "x": rel[0], "y": rel[1], "steps": ev.get("steps", 0),
                    "t": ev.get("t", 0)}
        elif typ == "scroll_pos":
            while out and out[-1]["type"] == "scroll":
                out.pop()            # the exact position replaces the wheel turns before it
            item = {"type": "scroll_to", "target": scroll_locator(ev.get("target") or {}),
                    "h": ev.get("h"), "v": ev.get("v"), "t": ev.get("t", 0)}
        elif typ == "window_opened":
            item = _draft_window(ev)
        elif typ == "window_closed" and ev.get("window_kind") == "form" and ev.get("title"):
            # a form that the previous step closed: the draft checks that it really closes
            item = {"type": "window_closed", "title": ev["title"], "t": ev.get("t", 0)}
        if item is not None:
            out.append(item)
    return out


def piece_title(piece):
    """Window title the draft connects to: the stable part of the first main-window title."""
    for ev in piece["events"]:
        if ev.get("window_kind") == "main" and ev.get("window_title"):
            return stable_title(ev["window_title"])
    for ev in piece["events"]:
        if ev.get("window_title"):
            return stable_title(ev["window_title"])
    return piece["label"]


def piece_draft(piece, draft_fn):
    """Draft steps YAML of one piece. draft_fn is testanything.draft_yaml. When the application
    was opened during the recording, a `start:` line opens it the same way (same command line)."""
    lines = draft_fn(piece_title(piece), to_draft_events(piece["events"])).splitlines()
    extra = []
    started = piece.get("started") or {}
    cmd = started.get("command_line") or started.get("exe")
    if cmd:
        extra.append(f"start: {json.dumps(cmd, ensure_ascii=False)}   # how it was opened "
                     "during the recording (check it)")
    via = describe_via(piece.get("via") or [])
    if via:
        extra.append(f"# opened from Windows: {via}")
    for i, ln in enumerate(lines):
        if ln.startswith("app:"):
            lines[i + 1:i + 1] = extra
            break
    return "\n".join(lines) + "\n"


def key_label(keys):
    """Readable key: «{VK_LWIN down}r{VK_LWIN up}» -> «Win+R»; other keys as the runner writes them."""
    m = WIN_COMBO.fullmatch(keys or "")
    if m:
        return "Win+" + m.group(1).upper()
    return "Win" if keys == "{VK_LWIN}" else keys or ""


def describe_via(events):
    """Short English note of the shell steps before a piece (keys, typed text, clicked result).
    A field is told once, with its final value, where the typing started."""
    finals = {(ev.get("field") or {}).get("fid"): ev.get("value") for ev in events
              if ev.get("type") == "field_value" and ev.get("value")}
    finals.pop(None, None)
    parts, used = [], set()
    for ev in events:
        typ, fld = ev.get("type"), ev.get("field") or {}
        fid, where = fld.get("fid"), fld.get("label") or "search"
        if typ in ("text", "field_value") and fid in used:
            continue
        if typ == "text" and ev.get("text"):
            parts.append(f"typed «{finals.get(fid, ev['text'])}» in «{where}»")
        elif typ == "field_value" and ev.get("value"):
            parts.append(f"typed «{ev['value']}» in «{where}»")
        elif typ == "click" and ev.get("name"):
            parts.append(f"clicked «{ev['name']}»")
        elif typ == "key" and ev.get("keys"):
            parts.append(f"pressed {key_label(ev['keys'])}")
        if typ in ("text", "field_value") and fid:
            used.add(fid)
    return "; ".join(parts)


# ------------------------------------------------------------------ readable summary (Greek)
def _clock(started_iso, t):
    try:
        base = datetime.datetime.fromisoformat(started_iso)
    except (TypeError, ValueError):
        return f"{t or 0:7.2f}"
    return (base + datetime.timedelta(seconds=t or 0)).strftime("%H:%M:%S")


def _field_name(fld):
    return fld.get("label") or fld.get("name") or fld.get("control_type") or "πεδίο"


WINDOW_KINDS_EL = {"menu": "μενού/λίστα", "message": "μήνυμα", "form": "παράθυρο",
                   "main": "κύριο παράθυρο"}


def _describe_window(ev):
    typ = ev.get("type")
    if typ == "window_opened":
        extra = ""
        if ev.get("kind") == "message":
            extra = f" μήνυμα: «{ev.get('text', '')}» κουμπιά: {', '.join(ev.get('buttons', []))}"
        return (f"Άνοιξε {WINDOW_KINDS_EL.get(ev.get('kind'), 'παράθυρο')} "
                f"«{ev.get('title', '')}»{extra}")
    if typ == "window_closed":
        return f"Έκλεισε «{ev.get('title', '')}»"
    if typ == "window_activated":
        return f"Μετάβαση στο «{ev.get('title', '')}»"
    return f"Ο τίτλος έγινε «{ev.get('title', '')}»"


def _describe_click(ev):
    how = {"right": "Δεξί κλικ", "middle": "Μεσαίο κλικ"}.get(ev.get("button"), "Κλικ")
    if ev.get("double"):
        how = "Διπλό κλικ"
    if ev.get("name"):
        where = "στο μενού " if ev.get("window_kind") == "menu" else ""
        return f"{how} {where}«{ev['name']}» ({ev.get('control_type', '')})"
    return f"{how} σε σημείο {ev.get('rel') or [ev.get('x'), ev.get('y')]} χωρίς όνομα"


def describe(ev):
    """One event -> one Greek line (without time and application)."""
    typ = ev.get("type")
    if typ == "app_started":
        cmd = ev.get("command_line") or ev.get("exe") or "?"
        return f"Άνοιξε η εφαρμογή {ev.get('exe_name', '')} (εντολή: {cmd})"
    if typ in ("window_opened", "window_closed", "window_activated", "title_changed"):
        return _describe_window(ev)
    if typ == "click":
        return _describe_click(ev)
    if typ == "text":
        return f"Πληκτρολόγηση «{ev.get('text', '')}» στο «{_field_name(ev.get('field') or {})}»"
    if typ == "field_value":
        return (f"Πεδίο «{_field_name(ev.get('field') or {})}» = «{ev.get('value', '')}»"
                f" (πριν: «{ev.get('before', '')}»)")
    if typ == "key":
        return f"Πλήκτρο {key_label(ev.get('keys', ''))}"
    if typ == "scroll":
        return f"Κύλιση {ev.get('steps', 0)}"
    if typ == "scroll_pos":
        tg = ev.get("target") or {}
        where = tg.get("name") or tg.get("control_type") or "λίστα"
        pos = [f"κάθετα {_pct(ev['v'])}" if ev.get("v") is not None else "",
               f"οριζόντια {_pct(ev['h'])}" if ev.get("h") is not None else ""]
        return f"Θέση κύλισης «{where}»: {', '.join(p for p in pos if p)}"
    return typ or "?"


def _pct(p):
    """60.1 -> «60,1%» (Greek decimal comma)."""
    return f"{p:g}".replace(".", ",") + "%"


def summary_lines(rec):
    """The whole recording as readable Greek lines, in order, with time and application."""
    out = []
    for ev in merge_double_clicks(rec.get("events", [])):
        app = app_label(ev["app"]) if ev.get("app") else ""
        out.append(f"{_clock(rec.get('started'), ev.get('t', 0))}  "
                   f"{'[' + app + '] ' if app else ''}{describe(ev)}")
    return out
