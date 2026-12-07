"""Γρήγορη ανάγνωση των στοιχείων ενός παραθύρου (Test Anything).

Το pywinauto ρωτά την εφαρμογή ξεχωριστά για κάθε στοιχείο και κάθε ιδιότητα (τύπος, handle,
όνομα, ορατό…): σε ένα παράθυρο με 500 στοιχεία αυτό είναι πάνω από 1000 ερωτήσεις ανάμεσα σε δύο
διεργασίες, περίπου 0,5 δευτ. ανά αναζήτηση (και πολλά δευτερόλεπτα σε μεγάλο ERP). Εδώ τα ίδια
στοιχεία έρχονται με ΜΙΑ ερώτηση UI Automation (CacheRequest + FindAllBuildCache), μαζί με όσες
ιδιότητες χρειάζεται η αναζήτηση.

Τα στοιχεία που επιστρέφει συμπεριφέρονται όπως τα UIAWrapper του pywinauto (κλικ, μοτίβα, θέση:
όλα ζωντανά), που φτιάχνεται μόνο για όσα χρησιμοποιηθούν. Μόνο ο τύπος, το handle και η κλάση
μένουν αποθηκευμένα (δεν αλλάζουν ποτέ). Το όνομα, το automation id και το «έχει τιμή;» της στιγμής
της ανάγνωσης κρατιούνται ως «φωτογραφία» (snap) που ισχύει SNAP_TTL δευτ., όσο κρατά μία
αναζήτηση, και σβήνει μόλις γίνει οτιδήποτε άλλο με το στοιχείο (κλικ, πληκτρολόγηση, θέση): μετά
διαβάζονται ξανά ζωντανά. Η ίδια η τιμή διαβάζεται πάντα ζωντανά (μεγάλα κείμενα δεν μεταφέρονται
σε κάθε αναζήτηση). Ίδια προβολή του δέντρου με το pywinauto (Control View: ίδια στοιχεία, ίδια
σειρά). Αν κάτι δεν γίνεται (όχι UIA, σφάλμα COM), επιστρέφει None και ο αυτοματισμός διαβάζει με
τον κανονικό, αργό τρόπο.
"""
import collections
import time

SNAP_TTL = 2.0                   # δευτ.: πόσο ισχύει το όνομα της μαζικής ανάγνωσης
SNAP_ATTR = "ta_snap"            # πού κρατιέται η «φωτογραφία» μέσα στο element_info

# Ιδιότητες UIA (UIAutomationClient.h)· ο αριθμός μένει αν η βιβλιοθήκη δεν έχει το όνομα.
_PROPS = {"ControlType": 30003, "Name": 30005, "AutomationId": 30011, "ClassName": 30012,
          "NativeWindowHandle": 30020, "IsOffscreen": 30022, "IsValuePatternAvailable": 30043}

# has_value: True = έχει τιμή (μοτίβο Value), False = δεν έχει, None = άγνωστο (διάβασε ζωντανά)
Snap = collections.namedtuple("Snap", "name aid has_value t")
_request = None


def _prop_id(uia, name):
    return getattr(uia.UIA_dll, f"UIA_{name}PropertyId", _PROPS[name])


def _cache_request(uia):
    """Ποιες ιδιότητες έρχονται μαζί με τα στοιχεία (μία φορά ανά εκτέλεση). Η προβολή του
    δέντρου μένει η προεπιλεγμένη (Control View), η ίδια με το FindAll του pywinauto."""
    global _request
    if _request is None:
        req = uia.iuia.CreateCacheRequest()
        for name in _PROPS:
            req.AddProperty(_prop_id(uia, name))
        _request = req
    return _request


def snap_of(e):
    """Η «φωτογραφία» (όνομα, id, έχει τιμή;) αν ισχύει ακόμα, αλλιώς None (= διάβασε ζωντανά)."""
    s = getattr(getattr(e, "element_info", None), SNAP_ATTR, None)
    return s if s is not None and time.monotonic() - s.t < SNAP_TTL else None


def _has_value(el, uia):
    try:
        v = el.GetCachedPropertyValue(_prop_id(uia, "IsValuePatternAvailable"))
    except Exception:
        return None
    return v if isinstance(v, bool) else None


class FastElement:
    """Στοιχείο της μαζικής ανάγνωσης. Όνομα, τύπος και id διαβάζονται χωρίς κόστος· το
    κανονικό UIAWrapper του pywinauto φτιάχνεται μόνο αν χρειαστεί (κλικ, θέση, μοτίβα…), γιατί
    χρειάζεται ~0,5 χιλιοστά του δευτ. το καθένα και τα περισσότερα στοιχεία απλώς ελέγχονται.
    Μόλις φτιαχτεί, η «φωτογραφία» σβήνει: μετά από ενέργεια όλα διαβάζονται ζωντανά."""
    __slots__ = ("element_info", "_wrapper", "_wrapper_cls")

    def __init__(self, info, wrapper_cls):
        self.element_info, self._wrapper, self._wrapper_cls = info, None, wrapper_cls

    def wrapper_object(self):
        if self._wrapper is None:
            setattr(self.element_info, SNAP_ATTR, None)
            self._wrapper = self._wrapper_cls(self.element_info)
        return self._wrapper

    def __getattr__(self, name):         # ό,τι άλλο (click_input, rectangle…): το UIAWrapper
        if name.startswith("__") or name in FastElement.__slots__:
            raise AttributeError(name)   # copy/pickle ή μισοφτιαγμένο αντικείμενο: όχι αναδρομή
        return getattr(self.wrapper_object(), name)

    def __eq__(self, other):             # όπως το pywinauto: ίδιο στοιχείο της οθόνης
        return self.element_info == getattr(other, "element_info", other)

    def __hash__(self):
        return hash(self.wrapper_object())

    def __repr__(self):
        return repr(self.wrapper_object())


def _wrap(el, uia, info_cls, wrapper_cls, now):
    """Ένα στοιχείο της μαζικής ανάγνωσης -> FastElement με τις αποθηκευμένες ιδιότητες."""
    info = info_cls(el)
    info.set_cache_strategy(cached=True)
    info._cached_control_type = uia.known_control_type_ids.get(el.CachedControlType)
    info._cached_handle = el.CachedNativeWindowHandle
    info._cached_class_name = el.CachedClassName or ""
    # όνομα / ορατό / κείμενο αλλάζουν: όποιος τα ξαναδιαβάσει αργότερα τα παίρνει ζωντανά
    info._get_name = info._get_current_name
    info._get_visible = info._get_current_visible
    info._get_rich_text = info._get_current_rich_text
    setattr(info, SNAP_ATTR, Snap(el.CachedName or "", el.CachedAutomationId or "",
                                  _has_value(el, uia), now))
    return FastElement(info, wrapper_cls)


def visible_descendants(w):
    """[ορατά στοιχεία του παραθύρου w] με μία ερώτηση UIA, με τη σειρά του δέντρου.
    None αν δεν γίνεται εδώ (τότε ο καλών διαβάζει με τον κανονικό τρόπο), και όταν κανένα
    στοιχείο δεν διαβάστηκε (π.χ. η εφαρμογή σταμάτησε να απαντά στη μέση)."""
    try:
        root = w.element_info.element
        from pywinauto.controls.uiawrapper import UIAWrapper
        from pywinauto.uia_defines import IUIA
        from pywinauto.uia_element_info import UIAElementInfo
        uia = IUIA()
        arr = root.FindAllBuildCache(uia.tree_scope["descendants"], uia.true_condition,
                                     _cache_request(uia))
        count = arr.Length
    except Exception:
        return None
    now, out, failed = time.monotonic(), [], 0
    for i in range(count):
        try:
            el = arr.GetElement(i)
            if not el.CachedIsOffscreen:
                out.append(_wrap(el, uia, UIAElementInfo, UIAWrapper, now))
        except Exception:
            failed += 1                  # στοιχείο που χάθηκε εκείνη τη στιγμή
    return None if count and failed == count else out
