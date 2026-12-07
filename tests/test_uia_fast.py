"""Δοκιμή: γρήγορη ανάγνωση στοιχείων (uia_fast.py).

Όλα τα στοιχεία ενός παραθύρου έρχονται με ΜΙΑ ερώτηση UI Automation, μαζί με τύπο, όνομα, id,
κλάση, handle, ορατότητα και «έχει τιμή;». Το UIAWrapper του pywinauto φτιάχνεται μόνο για όσα
χρησιμοποιηθούν (κλικ, θέση). Το όνομα της ανάγνωσης ισχύει λίγα δευτερόλεπτα και σβήνει με την
πρώτη ενέργεια στο στοιχείο· μετά διαβάζεται ζωντανά. Η τιμή διαβάζεται πάντα ζωντανά. Αν η
γρήγορη ανάγνωση δεν γίνεται, ο αυτοματισμός διαβάζει όπως πριν.
"""
import copy
import os
import sys
import tempfile
import types

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fakes  # noqa: E402

sys.path.insert(0, sys.argv[1] if len(sys.argv) > 1 else fakes.SCRIPTS)
fakes.install()
os.chdir(tempfile.mkdtemp())
import testanything as R  # noqa: E402
import uia_fast  # noqa: E402

results = []


def ok(cond, msg):
    results.append((bool(cond), msg))
    print(("PASS " if cond else "FAIL ") + msg)


# ------------------------------------------------ ψεύτικο UI Automation (COM) και pywinauto
NOT_SUPPORTED = object()                 # όπως το UIA: «δεν υποστηρίζεται» = αντικείμενο, όχι None


class ComEl:
    def __init__(self, rid, ctype, name, aid="", cls="", hwnd=0, offscreen=False, value=None,
                 broken=False):
        self.rid, self.CachedControlType, self.CachedName = rid, ctype, name
        self.CachedAutomationId, self.CachedClassName = aid, cls
        self.CachedNativeWindowHandle, self.CachedIsOffscreen = hwnd, offscreen
        self.value, self.broken, self.live_name = value, broken, name

    def GetCachedPropertyValue(self, pid):
        assert pid == 30043, pid         # μόνο «έχει τιμή;»· η τιμή διαβάζεται ζωντανά
        return NOT_SUPPORTED if self.value == "?" else self.value is not None


class Arr:
    def __init__(self, els):
        self.els = els
        self.Length = len(els)

    def GetElement(self, i):
        if self.els[i].broken:
            raise OSError("COMError: element not available")
        return self.els[i]


class Root:
    def __init__(self, els, fail=False):
        self.els, self.fail, self.calls = els, fail, 0

    def FindAllBuildCache(self, scope, cond, req):
        self.calls += 1
        if self.fail:
            raise OSError("COMError")
        assert scope == 4 and cond == "TRUE" and req.props
        return Arr(self.els)


class Req:
    def __init__(self):
        self.props = []

    def AddProperty(self, pid):
        self.props.append(pid)


class FakeIUIA:
    tree_scope = {"descendants": 4}
    true_condition = "TRUE"
    known_control_type_ids = {50000: "Button", 50004: "Edit", 50020: "Text"}
    UIA_dll = types.SimpleNamespace()
    iuia = types.SimpleNamespace(CreateCacheRequest=Req)


class FakeInfo:                          # όπως το UIAElementInfo του pywinauto 0.6.x
    def __init__(self, el):
        self.el = el
        self.live_reads = 0

    def set_cache_strategy(self, cached=None):
        self._cached_control_type = self._cached_handle = self._cached_class_name = None
        self._get_control_type = lambda: self._cached_control_type
        self._get_class_name = lambda: self._cached_class_name
        self._get_name = self._get_visible = self._get_rich_text = None

    def _get_current_name(self):
        self.live_reads += 1
        return self.el.live_name

    def _get_current_visible(self):
        return not self.el.CachedIsOffscreen

    def _get_current_rich_text(self):
        return self.el.live_name

    @property
    def name(self):
        return self._get_name()

    @property
    def control_type(self):
        return self._get_control_type()

    @property
    def class_name(self):
        return self._get_class_name()

    @property
    def automation_id(self):
        return "LIVE-" + self.el.CachedAutomationId

    def __eq__(self, other):
        return isinstance(other, FakeInfo) and self.el.rid == other.el.rid


class FakeWrapper:
    made = []

    def __init__(self, info):
        self.element_info = info
        FakeWrapper.made.append(self)

    def click_input(self):
        return f"click {self.element_info.el.CachedName}"

    @property
    def iface_value(self):
        v = self.element_info.el.value
        if v in (None, "?"):
            raise AttributeError("no value pattern")
        return types.SimpleNamespace(CurrentValue=v)

    def __hash__(self):
        return hash(self.element_info.el.rid)


sys.modules["pywinauto.uia_defines"].IUIA = FakeIUIA
sys.modules["pywinauto.uia_element_info"].UIAElementInfo = FakeInfo
sys.modules["pywinauto.controls.uiawrapper"].UIAWrapper = FakeWrapper


def window(root):
    return types.SimpleNamespace(element_info=types.SimpleNamespace(element=root))


# ------------------------------------------------ 1. μία ερώτηση, ορατά στοιχεία, με τη σειρά
els = [ComEl(1, 50000, "Αποθήκευση", aid="btnSave", cls="Button", hwnd=11),
       ComEl(2, 50000, "Κρυφό", offscreen=True),
       ComEl(3, 50004, "Σύνολο", aid="txtTotal", value="35,00"),
       ComEl(4, 50020, "Χάθηκε", broken=True),
       ComEl(5, 50020, "Κατάσταση"),
       ComEl(6, 50004, "Παλιό πεδίο", value="?")]
root = Root(els)
uia_fast._request = None
got = uia_fast.visible_descendants(window(root))
ok(root.calls == 1, "μία ερώτηση UIA για όλο το παράθυρο")
ok([R._name(e) for e in got] == ["Αποθήκευση", "Σύνολο", "Κατάσταση", "Παλιό πεδίο"],
   f"μόνο τα ορατά, με τη σειρά, χωρίς όσα χάθηκαν: {[R._name(e) for e in got]}")
ok(len(uia_fast._request.props) == 7, "η ερώτηση φέρνει 7 ιδιότητες μαζί (όχι την ίδια την τιμή)")
ok(FakeWrapper.made == [], "κανένα UIAWrapper ακόμα (φτιάχνεται μόνο αν χρειαστεί)")
save, total, status, old_field = got
ok(R._ctype(save) == "Button" and R._ctype(total) == "Edit" and R._aid(save) == "btnSave"
   and R._cls(save) == "Button" and save.element_info._cached_handle == 11,
   "τύπος, id, κλάση και handle χωρίς νέα ερώτηση")
ok(R._text_of(save) == "Αποθήκευση" and FakeWrapper.made == [],
   "χωρίς τιμή (κατά την εφαρμογή): μόνο το όνομα, χωρίς άλλη ερώτηση")
ok(all(e.element_info.live_reads == 0 for e in got), "το όνομα δεν ξαναζητήθηκε από την εφαρμογή")
ok(R._text_of(total) == "Σύνολο 35,00", "με τιμή: η τιμή διαβάζεται ζωντανά, όπως πριν")
ok(R._text_of(old_field) == "Παλιό πεδίο", "«έχει τιμή;» άγνωστο: δοκιμάζει ζωντανά, όπως πριν")

# ------------------------------------------------ 2. το UIAWrapper φτιάχνεται όταν χρειαστεί
made = len(FakeWrapper.made)
ok(save.click_input() == "click Αποθήκευση" and len(FakeWrapper.made) == made + 1,
   "κλικ: φτιάχνεται το UIAWrapper και κάνει το κλικ")
save.click_input()
ok(len(FakeWrapper.made) == made + 1, "το ίδιο UIAWrapper ξαναχρησιμοποιείται")
again = uia_fast.visible_descendants(window(Root(els)))
ok(save == again[0] and save != again[1] and R._same_el(save, again[0]),
   "ίδιο στοιχείο της οθόνης σε δύο αναγνώσεις: ίσα (όπως το pywinauto)")
ok(hash(save) == hash(again[0]), "hash όπως του UIAWrapper")
ok(copy.copy(again[1]) is not None, "αντίγραφο του στοιχείου: χωρίς ατέρμονη αναδρομή")

# ------------------------------------------------ 3. η «φωτογραφία» σβήνει: μετά ζωντανά
els[0].live_name = "Αποθήκευση (2)"
ok(R._name(save) == "Αποθήκευση (2)" and uia_fast.snap_of(save) is None,
   "μετά από ενέργεια (κλικ) στο στοιχείο: το όνομα διαβάζεται ζωντανά")
els[0].CachedName = "Αποθήκευση (2)"     # η νέα ανάγνωση φέρνει το όνομα εκείνης της στιγμής
fresh = uia_fast.visible_descendants(window(Root(els)))[0]
els[0].live_name = "Αποθήκευση (3)"
ok(R._name(fresh) == "Αποθήκευση (2)", "μέσα στο SNAP_TTL, χωρίς ενέργεια: το όνομα της ανάγνωσης")
info = fresh.element_info
setattr(info, uia_fast.SNAP_ATTR,
        getattr(info, uia_fast.SNAP_ATTR)._replace(t=uia_fast.time.monotonic() - 60))
ok(R._name(fresh) == "Αποθήκευση (3)" and info.live_reads == 1,
   "μετά το SNAP_TTL: το όνομα διαβάζεται ζωντανά (στοιχείο που κρατήθηκε)")
ok(R._aid(fresh) == "LIVE-btnSave", "μετά το SNAP_TTL: και το id ζωντανά")

# ------------------------------------------------ 4. όταν δεν γίνεται: όπως πριν
ok(uia_fast.visible_descendants(window(Root(els, fail=True))) is None,
   "σφάλμα COM -> None (ο αυτοματισμός διαβάζει ένα-ένα)")
ok(uia_fast.visible_descendants(window(Root([ComEl(9, 50000, "x", broken=True)] * 3))) is None,
   "κανένα στοιχείο δεν διαβάστηκε -> None (όχι κενό παράθυρο)")
ok(uia_fast.visible_descendants(window(Root([ComEl(9, 50000, "x", offscreen=True)]))) == [],
   "όλα κρυφά -> κενή λίστα (σωστό: δεν φαίνεται τίποτα)")
ok(uia_fast.visible_descendants(types.SimpleNamespace(element_info=object())) is None,
   "όχι UIA (π.χ. win32) -> None")
fake_el = fakes.El("Button", "OK")
ok(uia_fast.snap_of(fake_el) is None and R._name(fake_el) == "OK",
   "στοιχείο χωρίς «φωτογραφία»: κανονική ανάγνωση")

failed = [m for c_, m in results if not c_]
print(f"\n{len(results) - len(failed)} πέρασαν, {len(failed)} απέτυχαν")
sys.exit(1 if failed else 0)
