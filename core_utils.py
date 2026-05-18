import os
import sys
import re
import unicodedata
import random
import string
from datetime import datetime


def uygulama_klasoru():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def sablon_id_uret():
    ts  = datetime.now().strftime("%Y%m%d_%H%M%S")
    sfx = "".join(random.choices(string.ascii_uppercase + string.digits, k=3))
    return f"tmpl_{ts}_{sfx}"


def _safe_text(v):
    if v is None:
        return ""
    s = str(v).strip()
    return "" if s.lower() in ("nan", "none") else s


_PLACEHOLDER_VALUES = {
    "-", "--", "---", "tbd", "TBD", "Tbd",
    "n/a", "N/A", "na", "NA",
    "yok", "YOK", "bilinmiyor", "BELİRSİZ",
    "belirsiz", "?", "boş", "bos",
}

def _temizle(v):
    """TBD, -, N/A gibi yer tutucu değerleri boş stringe dönüştürür."""
    s = _safe_text(v)
    if s.lower() in {x.lower() for x in _PLACEHOLDER_VALUES}:
        return ""
    return s


def _normalize_key(v):
    s = _safe_text(v).strip()
    # "123.0" gibi float-string'leri "123"'e çevir
    try:
        f = float(s)
        if f == int(f):
            s = str(int(f))
    except (ValueError, TypeError, OverflowError):
        pass
    s = s.upper()
    tr = str.maketrans("ÇĞİIÖŞÜÂÎÛ", "CGIIOSUAIU")
    s = s.translate(tr)
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def header_normalize(value):
    """Excel kolon adlarını karşılaştırma için normalize eder."""
    if value is None:
        return ""
    s = str(value).strip().lower()
    tr = str.maketrans({
        "ç": "c", "Ç": "c",
        "ğ": "g", "Ğ": "g",
        "ı": "i", "İ": "i",
        "ö": "o", "Ö": "o",
        "ş": "s", "Ş": "s",
        "ü": "u", "Ü": "u",
        "â": "a", "Â": "a",
        "î": "i", "Î": "i",
        "û": "u", "Û": "u",
    })
    s = s.translate(tr)
    s = re.sub(r"[_\-.]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _tr_norm(s):
    s = s.strip()
    tablo = str.maketrans(
        "çÇğĞıIiİöÖşŞüÜâÂîÎûÛ",
        "cCgGiIiIoOssuUaAiIuU")
    return s.translate(tablo).upper()
