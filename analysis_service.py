# -*- coding: utf-8 -*-
"""
analysis_service.py — KKL Akıllı Analiz Merkezi servis katmanı

Bu sürüm app.py'nin yeni Akıllı Analiz Merkezi importlarıyla uyumludur:
STATUS_PENDING, STATUS_AUTO_ACCEPTED, STATUS_MANUAL_SELECTED, STATUS_IGNORED,
normalize_status, col_letter_of.

Ana düzeltmeler:
- Excel kolon harfi desteği: A, B, C...
- blok_onizleme sonucuna col_letters eklenir.
- Kontrol itemlarına col_letter ve status eklenir.
- Kuyruk satırı ve başlık satırı ayrı okunur.
- REV / YP yeni kuyruk sayılmaz, ilgili kuyruk bloğuna bağlanır.
- Birden fazla YP için yp_cols listesi tutulur; yp_col geriye uyumluluk için ilk YP'dir.
"""

from __future__ import annotations

import os
import re
import threading
from math import ceil
from typing import Any, Dict, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from config_store import cfg_kaydet, sablon_id_uret

# ── Varsayılan yapısal satır indeksleri (1-indexed, Excel sırası) ──
DEFAULT_SATIR_AYARLARI: Dict[str, int] = {
    "ktd_tip_satiri": 4,
    "kuyruk_satiri": 6,
    "baslik_satiri": 7,
    "ilk_veri_satiri": 8,
}

BLOK_BOYUTU_VARSAYILAN = 30
ORNEK_VERI_SATIR_SAYISI = 5

# ── Yeni UI status sabitleri ─────────────────────────────────────
STATUS_PENDING = "pending"
STATUS_AUTO_ACCEPTED = "auto_accepted"
STATUS_MANUAL_SELECTED = "manual_selected"
STATUS_IGNORED = "ignored"

_STATUS_COMPAT: Dict[str, str] = {
    "": STATUS_PENDING,
    "kontrol": STATUS_PENDING,
    "kontrol öneriliyor": STATUS_PENDING,
    "kontrol oneriliyor": STATUS_PENDING,
    "pending": STATUS_PENDING,
    "otomatik": STATUS_AUTO_ACCEPTED,
    "otomatik kabul": STATUS_AUTO_ACCEPTED,
    "otomatik kabul et": STATUS_AUTO_ACCEPTED,
    "auto_accepted": STATUS_AUTO_ACCEPTED,
    "manuel": STATUS_MANUAL_SELECTED,
    "manuel seçildi": STATUS_MANUAL_SELECTED,
    "manuel secildi": STATUS_MANUAL_SELECTED,
    "manual_selected": STATUS_MANUAL_SELECTED,
    "ignored": STATUS_IGNORED,
    "yok say": STATUS_IGNORED,
    "yoksay": STATUS_IGNORED,
}

# ── Bilinen sabit kolon başlıkları (normalize edilmiş) ───────────
_SABIT_KOLONLAR = frozenset({
    "no",
    "ref parca no", "ref parça no",
    "parca adi ingilizce", "parça adı ingilizce",
    "parca adi turkce", "parça adı türkçe", "parça adı turkce",
    "parca adi (ingilizce)", "parça adı (ingilizce)", "parça adı (i̇ngilizce)",
    "parca adi (turkce)", "parça adı (türkçe)",
    "parca no", "parça no",
    "parca no ref", "parça no ref",
    "adet", "birim", "miktar", "nsn",
})

_REV_NORMS = frozenset({
    "rev", "rev.", "revizyon", "revızyon", "revision", "revizyon no", "rev no", "revno",
})

_YP_NORMS = frozenset({
    "yp", "y/p", "y p", "yapisal", "yapsal", "yapısal",
    "yapisal alti", "yapsal alti", "yapısal altı",
})

_ATLA_KUYRUK_NORMS = frozenset({
    "kuyruk", "kuyruk no", "kuyruk numarasi", "kuyruk numarası",
})

# Bilinen özel/kontrol kolon eşlemesi (norm → görünür ad)
# Not: Demonte / Ek Ürünler kullanıcı isteğine göre kuyruk olabilecek özel değerlerdir;
# bu yüzden kontrol kolonuna otomatik düşürülmez.
_OZEL_KOLON_MAP: Dict[str, str] = {
    "unite yapsal alti": "Ünite Yapısal Altı",
    "unite yapisal alti": "Ünite Yapısal Altı",
    "ünite yapısal altı": "Ünite Yapısal Altı",
    "unite yapısal altı": "Ünite Yapısal Altı",
    "nsn": "NSN",
    "uretici kodu": "Üretici Kodu",
    "üretici kodu": "Üretici Kodu",
    "uretici kod": "Üretici Kodu",
    "aciklama": "Açıklama",
    "açıklama": "Açıklama",
    "not": "Not",
    "notlar": "Notlar",
}

# ════════════════════════════════════════════════════════════════
#  Yardımcılar
# ════════════════════════════════════════════════════════════════

def _col_norm(v: Any) -> str:
    """Kolon başlığını karşılaştırma için normalize eder."""
    if v is None:
        return ""
    s = str(v).strip().lower()
    tbl = str.maketrans(
        "çÇğĞıIiİöÖşŞüÜâÂîÎûÛ",
        "cCgGiIiIoOssuUaAiIuU",
    )
    s = s.translate(tbl)
    s = re.sub(r"[_\-.]+", " ", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def _cell_str(v: Any) -> str:
    """Excel hücre değerini temiz stringe çevirir. '123.0' → '123'"""
    if v is None:
        return ""
    s = str(v).strip()
    if s.lower() in ("nan", "none", ""):
        return ""
    try:
        f = float(s)
        if f == int(f):
            return str(int(f))
    except (ValueError, TypeError, OverflowError):
        pass
    return s


def _is_rev(norm_val: str) -> bool:
    return norm_val in _REV_NORMS


def _is_yp(norm_val: str) -> bool:
    return norm_val in _YP_NORMS


def col_letter_of(col_idx_0: int) -> str:
    """0-indexed kolon indexini Excel harfine çevirir. 0=A, 6=G."""
    try:
        return get_column_letter(int(col_idx_0) + 1)
    except Exception:
        return "?"


def normalize_status(raw: Any) -> str:
    """Eski/yeni karar stringlerini yeni status formatına dönüştürür."""
    key = _col_norm(raw)
    if key in _STATUS_COMPAT:
        return _STATUS_COMPAT[key]
    raw_s = str(raw or "").strip()
    return raw_s if raw_s in {
        STATUS_PENDING, STATUS_AUTO_ACCEPTED, STATUS_MANUAL_SELECTED, STATUS_IGNORED
    } else STATUS_PENDING


# ════════════════════════════════════════════════════════════════
#  Cache
# ════════════════════════════════════════════════════════════════

_analiz_cache: Dict[str, Any] = {}
_cache_lock = threading.Lock()


def _dosya_parmak_izi(file_path: str) -> str:
    try:
        st = os.stat(file_path)
        return f"{os.path.abspath(file_path)}|{st.st_mtime:.3f}|{st.st_size}"
    except OSError:
        return os.path.abspath(file_path)


def _cache_key(file_path: str, sheet_name: str, satir_ayarlari: Optional[dict] = None) -> str:
    pf = _dosya_parmak_izi(file_path)
    sa_str = ""
    if satir_ayarlari:
        sa_str = "|".join(f"{k}={v}" for k, v in sorted(satir_ayarlari.items()))
    return f"{pf}::{sheet_name}::{sa_str}"


def cache_temizle(file_path: str = "", sheet_name: str = "") -> None:
    """Cache temizler. Boş argümanlar = tüm cache."""
    with _cache_lock:
        if not file_path:
            _analiz_cache.clear()
            return
        prefix = _dosya_parmak_izi(file_path)
        if sheet_name:
            prefix = f"{prefix}::{sheet_name}"
        for key in [k for k in list(_analiz_cache) if prefix in k]:
            del _analiz_cache[key]


def _satir_ayari_normalize(satir_ayarlari: Optional[dict]) -> Dict[str, int]:
    sa = dict(DEFAULT_SATIR_AYARLARI)
    if satir_ayarlari:
        for k, v in satir_ayarlari.items():
            if k in sa:
                try:
                    sa[k] = max(1, int(v))
                except (ValueError, TypeError):
                    pass
    return sa


# ════════════════════════════════════════════════════════════════
#  Hızlı ön analiz
# ════════════════════════════════════════════════════════════════

def hizli_on_analiz(
    file_path: str,
    sheet_name: str,
    satir_ayarlari: Optional[dict] = None,
) -> Dict[str, Any]:
    sa = _satir_ayari_normalize(satir_ayarlari)
    ck = _cache_key(file_path, sheet_name, sa)
    with _cache_lock:
        if ck in _analiz_cache:
            return _analiz_cache[ck]
    sonuc = _hesapla_on_analiz(file_path, sheet_name, sa)
    with _cache_lock:
        _analiz_cache[ck] = sonuc
    return sonuc


def _ws_boyutlari(ws) -> Tuple[int, int]:
    try:
        return int(ws.max_row or 0), int(ws.max_column or 0)
    except Exception:
        return 0, 0


def _satir_oku(ws, row_no: int) -> List[Any]:
    try:
        for row in ws.iter_rows(min_row=row_no, max_row=row_no, values_only=True):
            return list(row)
    except Exception:
        pass
    return []


def _satirlar_oku(ws, min_row: int, max_row: int) -> List[List[Any]]:
    try:
        return [list(r) for r in ws.iter_rows(min_row=min_row, max_row=max_row, values_only=True)]
    except Exception:
        return []


def _hesapla_on_analiz(file_path: str, sheet_name: str, sa: dict) -> Dict[str, Any]:
    wb = None
    try:
        wb = load_workbook(file_path, read_only=True, data_only=True)
        if sheet_name not in wb.sheetnames:
            return {"hata": f"Sheet bulunamadı: '{sheet_name}'", "sheet_name": sheet_name}
        ws = wb[sheet_name]
        max_row, max_col = _ws_boyutlari(ws)

        ktd_tip_row = _satir_oku(ws, sa["ktd_tip_satiri"])
        kuyruk_row = _satir_oku(ws, sa["kuyruk_satiri"])
        baslik_row = _satir_oku(ws, sa["baslik_satiri"])
        ilk_veri = sa["ilk_veri_satiri"]
        ornek_satirlar = _satirlar_oku(ws, ilk_veri, ilk_veri + ORNEK_VERI_SATIR_SAYISI - 1)
    except Exception as exc:
        return {"hata": str(exc), "sheet_name": sheet_name}
    finally:
        if wb:
            try:
                wb.close()
            except Exception:
                pass

    same_row = sa["kuyruk_satiri"] == sa["baslik_satiri"]

    # Başlık kolonları sadece baslik_row'dan gelir.
    baslik_kolonlari: Dict[int, str] = {}
    for i, v in enumerate(baslik_row):
        s = _cell_str(v)
        if s:
            baslik_kolonlari[i] = s

    # Sabit kolon bölgesi biter.
    sabit_bitis = -1
    for i, baslik in baslik_kolonlari.items():
        if _col_norm(baslik) in _SABIT_KOLONLAR:
            sabit_bitis = max(sabit_bitis, i)
    if sabit_bitis < 0:
        sabit_bitis = min(7, max(0, len(baslik_row) - 1))

    max_scan_col = max(max_col or 0, len(kuyruk_row), len(baslik_row), len(ktd_tip_row))

    # 1) Gerçek kuyruk kolonları sadece kuyruk satırından alınır.
    kuyruklar: List[dict] = []
    ktd_tipler: List[str] = []
    for col in range(sabit_bitis + 1, max_scan_col):
        val = _cell_str(kuyruk_row[col]) if col < len(kuyruk_row) else ""
        if not val:
            continue
        val_n = _col_norm(val)
        if _is_rev(val_n) or _is_yp(val_n) or val_n in _ATLA_KUYRUK_NORMS:
            continue

        ktd_tip = _cell_str(ktd_tip_row[col]) if col < len(ktd_tip_row) else ""
        if ktd_tip and ktd_tip not in ktd_tipler:
            ktd_tipler.append(ktd_tip)

        kuyruklar.append({
            "ad": val,
            "seri_col": col,
            "rev_col": None,
            "yp_col": None,
            "yp_cols": [],
            "helper_cols": [],
            "ktd_tip": ktd_tip,
            "sutun_sayisi": 1,
        })

    rev_kolonlar_set: set[int] = set()
    yp_kolonlar_set: set[int] = set()

    # 2) Her gerçek kuyruğun bloğu içinde REV / YP yardımcı kolonlarını bul.
    for i, kq in enumerate(kuyruklar):
        start = int(kq["seri_col"])
        end = int(kuyruklar[i + 1]["seri_col"]) if i + 1 < len(kuyruklar) else max_scan_col
        kq["sutun_sayisi"] = max(1, end - start)
        helpers: List[dict] = []

        # aynı satırda ise start+1'den sonrasındaki REV/YP'ler helper'dır.
        # farklı satırda ise esasen baslik_row taranır, gerekirse kuyruk_row fallback olur.
        for c in range(start + 1, end):
            token = ""
            b_val = _cell_str(baslik_row[c]) if c < len(baslik_row) else ""
            b_n = _col_norm(b_val)
            if _is_rev(b_n) or _is_yp(b_n):
                token = b_n
            elif not same_row:
                k_val = _cell_str(kuyruk_row[c]) if c < len(kuyruk_row) else ""
                k_n = _col_norm(k_val)
                if _is_rev(k_n) or _is_yp(k_n):
                    token = k_n

            if _is_rev(token):
                rev_kolonlar_set.add(c)
                if kq["rev_col"] is None:
                    kq["rev_col"] = c
                helpers.append({"type": "REV", "col": c, "col_letter": col_letter_of(c)})
            elif _is_yp(token):
                yp_kolonlar_set.add(c)
                kq["yp_cols"].append(c)
                if kq["yp_col"] is None:
                    kq["yp_col"] = c
                helpers.append({"type": "YP", "col": c, "col_letter": col_letter_of(c)})
        kq["helper_cols"] = helpers

    rev_kolonlar = sorted(rev_kolonlar_set)
    yp_kolonlar = sorted(yp_kolonlar_set)
    seri_col_set = {int(kq["seri_col"]) for kq in kuyruklar}

    # 3) Kolon rolleri ve kontrol listesi.
    kolon_rolleri: Dict[int, dict] = {}
    kontrol_kolonlar: List[dict] = []

    for col_idx, baslik in baslik_kolonlari.items():
        bn = _col_norm(baslik)
        col_letter = col_letter_of(col_idx)

        if col_idx <= sabit_bitis:
            kolon_rolleri[col_idx] = {
                "rol": "sabit", "karar": "otomatik", "baslik": baslik,
                "col_letter": col_letter,
            }
            continue
        if col_idx in seri_col_set:
            kolon_rolleri[col_idx] = {
                "rol": "seri", "karar": "otomatik", "baslik": baslik,
                "col_letter": col_letter,
            }
            continue
        if col_idx in rev_kolonlar_set:
            kolon_rolleri[col_idx] = {
                "rol": "rev", "karar": "otomatik", "baslik": baslik,
                "col_letter": col_letter,
            }
            continue
        if col_idx in yp_kolonlar_set:
            kolon_rolleri[col_idx] = {
                "rol": "yp", "karar": "otomatik", "baslik": baslik,
                "col_letter": col_letter,
            }
            continue

        ozel_ad = _OZEL_KOLON_MAP.get(bn)
        if ozel_ad:
            kolon_rolleri[col_idx] = {
                "rol": "ozel", "karar": STATUS_PENDING, "baslik": baslik,
                "ozel_ad": ozel_ad, "col_letter": col_letter,
            }
            kontrol_kolonlar.append({
                "col_idx": col_idx,
                "col_letter": col_letter,
                "baslik": baslik,
                "gosterim": ozel_ad,
                "kind": "special_field",
                "status": STATUS_PENDING,
                "karar": "kontrol",  # eski UI uyumluluğu
                "sebep": "Özel alan",
            })
            continue

        # Sadece başlık satırındaki gerçek tanımsız hücreleri kontrol listesine at.
        kolon_rolleri[col_idx] = {
            "rol": "bilinmiyor", "karar": STATUS_PENDING, "baslik": baslik,
            "col_letter": col_letter,
        }
        kontrol_kolonlar.append({
            "col_idx": col_idx,
            "col_letter": col_letter,
            "baslik": baslik,
            "gosterim": baslik,
            "kind": "unknown",
            "status": STATUS_PENDING,
            "karar": "kontrol",
            "sebep": "Tanımsız kolon",
        })

    # Başlık satırında yazmayan ama tespit edilen yardımcı kolonları role ekle.
    for c in sorted(rev_kolonlar_set | yp_kolonlar_set | seri_col_set):
        if c not in kolon_rolleri:
            kolon_rolleri[c] = {
                "rol": "rev" if c in rev_kolonlar_set else ("yp" if c in yp_kolonlar_set else "seri"),
                "karar": "otomatik",
                "baslik": _cell_str(baslik_row[c]) if c < len(baslik_row) else "",
                "col_letter": col_letter_of(c),
            }

    oruntu = _tespit_oruntu(kuyruklar)

    return {
        "hata": None,
        "sheet_name": sheet_name,
        "max_row": max_row,
        "max_column": max_col,
        "satir_ayarlari": sa,
        "sabit_bitis": sabit_bitis,
        "kuyruklar": kuyruklar,
        "rev_kolonlar": rev_kolonlar,
        "yp_kolonlar": yp_kolonlar,
        "ktd_tipler": ktd_tipler,
        "baslik_kolonlari": baslik_kolonlari,
        "kolon_rolleri": kolon_rolleri,
        "kontrol_kolonlar": kontrol_kolonlar,
        "oruntu": oruntu,
        "ornek_satirlar": ornek_satirlar,
        "baslik_row": baslik_row,
        "kuyruk_row": kuyruk_row,
        "ktd_tip_row": ktd_tip_row,
    }


def _tespit_oruntu(kuyruklar: List[dict]) -> str:
    has_rev = any(kq.get("rev_col") is not None for kq in kuyruklar)
    has_yp = any((kq.get("yp_cols") or []) for kq in kuyruklar)
    if has_rev and has_yp:
        return "kuyruk+rev+yp"
    if has_rev:
        return "kuyruk+rev"
    if has_yp:
        return "kuyruk+yp"
    return "kuyruk"


# ════════════════════════════════════════════════════════════════
#  Blok önizleme
# ════════════════════════════════════════════════════════════════

def blok_onizleme(
    file_path: str,
    sheet_name: str,
    blok_no: int = 0,
    blok_boyutu: int = BLOK_BOYUTU_VARSAYILAN,
    satir_ayarlari: Optional[dict] = None,
    max_satirlar: int = 30,
) -> Dict[str, Any]:
    sa = _satir_ayari_normalize(satir_ayarlari)
    ck = f"blok::{_cache_key(file_path, sheet_name, sa)}::{blok_no}::{blok_boyutu}::{max_satirlar}"
    with _cache_lock:
        if ck in _analiz_cache:
            return _analiz_cache[ck]
    sonuc = _hesapla_blok(file_path, sheet_name, blok_no, blok_boyutu, sa, max_satirlar)
    with _cache_lock:
        _analiz_cache[ck] = sonuc
    return sonuc


def _hesapla_blok(
    file_path: str,
    sheet_name: str,
    blok_no: int,
    blok_boyutu: int,
    sa: dict,
    max_satirlar: int,
) -> Dict[str, Any]:
    wb = None
    try:
        wb = load_workbook(file_path, read_only=True, data_only=True)
        if sheet_name not in wb.sheetnames:
            return {"hata": f"Sheet bulunamadı: '{sheet_name}'"}
        ws = wb[sheet_name]
        _, max_col_ws = _ws_boyutlari(ws)

        min_col = blok_no * blok_boyutu + 1  # 1-indexed
        max_col_blok = min(min_col + blok_boyutu - 1, max_col_ws or 9999)
        if min_col > (max_col_ws or 0):
            return {
                "hata": None,
                "blok_no": blok_no,
                "blok_boyutu": blok_boyutu,
                "min_col_1indexed": min_col,
                "max_col_1indexed": max_col_blok,
                "header_satirlari": {},
                "veri_satirlari": [],
                "col_range": [],
                "col_letters": [],
            }

        header_satirlari: Dict[int, List[Any]] = {}
        for r_no in sorted({sa["kuyruk_satiri"], sa["baslik_satiri"]}):
            for row in ws.iter_rows(
                min_row=r_no, max_row=r_no,
                min_col=min_col, max_col=max_col_blok,
                values_only=True,
            ):
                header_satirlari[r_no] = list(row)
                break

        veri_satirlari: List[List[Any]] = []
        for row in ws.iter_rows(
            min_row=sa["ilk_veri_satiri"],
            max_row=sa["ilk_veri_satiri"] + max_satirlar * 2,
            min_col=min_col,
            max_col=max_col_blok,
            values_only=True,
        ):
            if any(v is not None and _cell_str(v) for v in row):
                veri_satirlari.append(list(row))
            if len(veri_satirlari) >= max_satirlar:
                break

        col_range = list(range(min_col - 1, max_col_blok))  # 0-indexed
        col_letters = [col_letter_of(c) for c in col_range]

        return {
            "hata": None,
            "blok_no": blok_no,
            "blok_boyutu": blok_boyutu,
            "min_col_1indexed": min_col,
            "max_col_1indexed": max_col_blok,
            "header_satirlari": header_satirlari,
            "veri_satirlari": veri_satirlari,
            "col_range": col_range,
            "col_letters": col_letters,
        }
    except Exception as exc:
        return {"hata": str(exc)}
    finally:
        if wb:
            try:
                wb.close()
            except Exception:
                pass


# ════════════════════════════════════════════════════════════════
#  Profil yönetimi
# ════════════════════════════════════════════════════════════════

def profil_yukle(cfg: dict, file_path: str, sheet_name: str) -> Optional[dict]:
    norm_yol = os.path.normcase(os.path.abspath(file_path))
    for p in cfg.get("ktd_esleme_profilleri", []):
        p_yol = os.path.normcase(os.path.abspath(p.get("ktd_yolu", "")))
        if p_yol == norm_yol and p.get("sheet_name") == sheet_name:
            return p
    return None


def profil_kaydet_cfg(
    cfg: dict,
    file_path: str,
    sheet_name: str,
    profil_veri: dict,
) -> dict:
    profiller: list = cfg.setdefault("ktd_esleme_profilleri", [])
    mevcut = profil_yukle(cfg, file_path, sheet_name)

    # status değerlerini normalize et
    kolon_kararlari = {}
    for k, v in dict(profil_veri.get("kolon_kararlari") or {}).items():
        kolon_kararlari[str(k)] = normalize_status(v)

    yeni: dict = {
        "id": (mevcut or {}).get("id") or sablon_id_uret(),
        "ktd_yolu": os.path.abspath(file_path),
        "sheet_name": sheet_name,
        "satir_ayarlari": dict(profil_veri.get("satir_ayarlari") or DEFAULT_SATIR_AYARLARI),
        "kolon_kararlari": kolon_kararlari,
        "ktd_tipler": list(profil_veri.get("ktd_tipler") or []),
        "blok_tercihi": int(profil_veri.get("blok_tercihi") or 0),
        "notlar": str(profil_veri.get("notlar") or ""),
    }

    if mevcut:
        mevcut.update(yeni)
        kaydedilen = mevcut
    else:
        profiller.append(yeni)
        kaydedilen = yeni

    cfg_kaydet(cfg)
    cache_temizle(file_path, sheet_name)
    return kaydedilen


# ════════════════════════════════════════════════════════════════
#  Profil test simülasyonu
# ════════════════════════════════════════════════════════════════

def profil_test_simule(
    file_path: str,
    sheet_name: str,
    satir_ayarlari: Optional[dict] = None,
    kolon_kararlari: Optional[dict] = None,
) -> Dict[str, Any]:
    try:
        analiz = hizli_on_analiz(file_path, sheet_name, satir_ayarlari)
        if analiz.get("hata"):
            return {"success": False, "hata": analiz["hata"]}

        kuyruklar = analiz.get("kuyruklar", [])
        kontrol_kols = analiz.get("kontrol_kolonlar", [])
        kk = kolon_kararlari or {}

        kontrol_onerilen = sum(
            1 for k in kontrol_kols
            if normalize_status(kk.get(str(k["col_idx"]), STATUS_PENDING)) == STATUS_PENDING
        )
        ozel_alan_sayisi = sum(1 for k in kontrol_kols if k.get("sebep") == "Özel alan")

        riskler: List[str] = []
        if not kuyruklar:
            riskler.append("Kuyruk bulunamadı — satır ayarlarını kontrol edin.")
        max_col = analiz.get("max_column", 0)
        if max_col > 150:
            riskler.append(f"Çok fazla sütun ({max_col}) — üretim yavaş olabilir.")
        if analiz.get("oruntu") == "kuyruk" and len(kuyruklar) > 1:
            riskler.append("REV / YP sütunu tespit edilmedi.")

        return {
            "success": True,
            "kuyruk_sayisi": len(kuyruklar),
            "kontrol_onerilen": kontrol_onerilen,
            "ozel_alan_sayisi": ozel_alan_sayisi,
            "riskler": riskler,
            "oruntu": analiz.get("oruntu", ""),
            "ktd_tipler": analiz.get("ktd_tipler", []),
            "max_row": analiz.get("max_row", 0),
            "max_column": max_col,
        }
    except Exception as exc:
        return {"success": False, "hata": str(exc)}


# ════════════════════════════════════════════════════════════════
#  Blok sayısı
# ════════════════════════════════════════════════════════════════

def max_blok_sayisi(max_col: int, blok_boyutu: int = BLOK_BOYUTU_VARSAYILAN) -> int:
    """0-indexed max blok no döner."""
    try:
        max_col = int(max_col)
    except Exception:
        max_col = 0
    if max_col <= 0:
        return 0
    return max(0, ceil(max_col / blok_boyutu) - 1)
