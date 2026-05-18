# -*- coding: utf-8 -*-
from __future__ import annotations
import base64
import copy
import os
import re
from io import BytesIO
from datetime import datetime
import hashlib
import unicodedata

from openpyxl import load_workbook, Workbook
from openpyxl.formatting.rule import Rule, FormatObject, IconSet
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from core_utils import _safe_text, _temizle, _normalize_key
from config_store import cfg_oku, ikame_adaylari_getir, _ikame_grubu_bul

PARAMETRELER = [
    "Ünite Takılı Değil", "Ünite Yapısal Altı", "Etiket Yok", "Etiket Hasarlı",
    "Etikette NSN Yok", "Etikette Tarih Var, NSN Yok", "İsim Hatası (ENG)",
    "İsim Hatası (TR-ENG)", "Parça Numarası Hatalı", "İş Emri Hatalı",
    "Revizyon Hatası", "İş Emri ve Revizyon Hatası", "Diğer",
]

# [YENİ v4] Türü sütunu için veri doğrulama değerleri
UNITE_YAPSAL_ALTI_DV = ["Evet", "Hayır"]
SABLON_MIKTAR_MODLARI = [("bagimli", "Miktar Bağımlı"), ("bagimsiz", "Miktar Bağımsız")]


# Q sütunu koşullu biçimlendirme: değer → arka plan rengi (ARGB)
Q_CF_RENK = {
    "Ünite Takılı Değil":           "FFFF0000",
    "Ünite Yapısal Altı":           "FF92D050",
    "Etiket Yok":                   "FFFFC000",
    "Etiket Hasarlı":               "FFFFC000",
    "Etikette NSN Yok":             "FFFFC000",
    "Etikette Tarih Var, NSN Yok":  "FFFFC000",
    "İsim Hatası (ENG)":            "FFFFC000",
    "İsim Hatası (TR-ENG)":         "FFFFC000",
    "Parça Numarası Hatalı":        "FFFFC000",
    "İş Emri Hatalı":               "FFFFC000",
    "Revizyon Hatası":              "FFFFC000",
    "İş Emri ve Revizyon Hatası":   "FFFFC000",
    "Diğer":                        "FFFFFF00",
}

# KTD sütun başlığı → KKL sütun başlığı eşleştirmesi
# [GÜNCELLEME v4] "Ünite Yapısal Altı" → "Türü" eklendi
KTD_KKL_ESLEME = {
    "Parça Adı (İngilizce)": "Parça Adı-EN",
    "Parça Adı (Türkçe)":    "Parça Adı-TR",
    "Parça No":              "Parça No",
    "Parça No REF":          "Üretici Kodu",
    "NSN":                   "NSN",
    "Adet":                  "Adet",
}




REFERANS_ZORUNLU_BASLIKLAR = [
    "SATIR NO", "TİP ADI", "PARÇA NO",
    "PARÇA ADI(TR)", "PARÇA ADI (EN)", "MİKTAR", "BİRİM",
]

# [YENİ v16] Gömülü çıktı masterı

OUTPUT_TEMPLATE_B64 = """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"""


def extract_ktd_items(parcalar_df, ktd_col_map, seri_col, rev_col, sheet_name, queue_name):
    """KTD DataFrame satırlarını normalize ederek düz bir ürün listesi üretir."""
    items = []
    if parcalar_df is None:
        return items

    norm_col_map = {}
    for header, col_idx in (ktd_col_map or {}).items():
        norm_col_map[_normalize_key(header)] = col_idx

    def getv(row, *alts):
        for alt in alts:
            idx = norm_col_map.get(_normalize_key(alt))
            if idx is not None and idx < len(row):
                return _safe_text(row.iloc[idx])
        return ""

    for raw_row_index, row in parcalar_df.iterrows():
        items.append({
            "sheet_name": _safe_text(sheet_name),
            "queue_name": _safe_text(queue_name),
            "part_no": getv(row, "Parca No"),
            "part_name_tr": getv(row, "Parca Adi Turkce", "Parca Adi (Turkce)", "Parca Adi TR"),
            "part_name_en": getv(row, "Parca Adi Ingilizce", "Parca Adi (Ingilizce)", "Parca Adi EN"),
            "manufacturer_code": getv(row, "Parca No REF", "Uretici Kodu"),
            "nsn": getv(row, "NSN"),
            "physical_serial_no": _safe_text(row.iloc[seri_col]) if seri_col < len(row) else "",
            "physical_revision": _safe_text(row.iloc[rev_col]) if (rev_col is not None and rev_col < len(row)) else "",
            "raw_row_index": int(raw_row_index),
        })
    return items

def _ktd_item_identity(item):
    item = item or {}
    return (
        _safe_text(item.get("sheet_name")),
        _safe_text(item.get("queue_name")),
        int(item.get("raw_row_index") or 0),
        _safe_text(item.get("part_no")),
    )


def _ktd_item_match_type(template_item, item, ikame_norm=None):
    template_part_no = _safe_text((template_item or {}).get("part_no") or (template_item or {}).get("parca_no"))
    template_norm = _normalize_key(template_part_no)
    item_norm = _normalize_key(_safe_text((item or {}).get("part_no")))
    ikame_norm = set(ikame_norm or [])
    if template_norm and item_norm == template_norm:
        return "direct"
    if ikame_norm and item_norm in ikame_norm and item_norm != template_norm:
        return "substitute"
    if item:
        return "fallback"
    return "none"


def _next_available_physical_match(template_item, direct_pool, substitute_pool, fallback_pool, used_item_ids, used_serials, ikame_norm=None):
    for pool_name, pool in (("direct", direct_pool), ("substitute", substitute_pool), ("fallback", fallback_pool)):
        for item in pool:
            item_id = _ktd_item_identity(item)
            serial_key = _normalize_key(_safe_text(item.get("physical_serial_no")))
            if item_id in used_item_ids:
                continue
            if serial_key and serial_key in used_serials:
                continue
            return item, _ktd_item_match_type(template_item, item, ikame_norm=ikame_norm or set())
    return {}, "none"


def resolve_substitute_serial(template_item, direct_matches, all_ktd_items, cfg, selected_match=None, used_item_ids=None, used_serials=None):
    """Direct eşleşmede seri yoksa ikame grubundan fiziksel seri no çözmeye çalışır."""
    direct_matches = list(direct_matches or [])
    all_ktd_items = list(all_ktd_items or [])
    template_item = template_item or {}
    selected_match = selected_match or {}
    used_item_ids = set(used_item_ids or [])
    used_serials = set(used_serials or [])

    template_part_no = _safe_text(
        template_item.get("part_no") or template_item.get("parca_no")
    )
    ikame_adaylari = ikame_adaylari_getir(cfg or {}, template_part_no)
    ikame_normlar = {_normalize_key(x) for x in ikame_adaylari if _safe_text(x)}

    if selected_match:
        serial_no = _safe_text(selected_match.get("physical_serial_no"))
        source_part_no = _safe_text(selected_match.get("part_no"))
        if serial_no:
            return {
                "status": "substitute_serial"
                    if _normalize_key(source_part_no) in ikame_normlar and _normalize_key(source_part_no) != _normalize_key(template_part_no)
                    else "direct_serial",
                "serial_no": serial_no,
                "revision": _safe_text(selected_match.get("physical_revision")),
                "source_part_no": source_part_no,
            }
        return {
            "status": "missing_serial",
            "serial_no": "",
            "revision": "",
            "source_part_no": source_part_no,
        }

    for item in direct_matches:
        item_id = _ktd_item_identity(item)
        serial_key = _normalize_key(_safe_text(item.get("physical_serial_no")))
        if item_id in used_item_ids:
            continue
        if serial_key and serial_key in used_serials:
            continue
        serial_no = _safe_text(item.get("physical_serial_no"))
        if serial_no:
            return {
                "status": "direct_serial",
                "serial_no": serial_no,
                "revision": _safe_text(item.get("physical_revision")),
                "source_part_no": _safe_text(item.get("part_no")),
            }

    for item in all_ktd_items:
        item_part_no = _safe_text(item.get("part_no"))
        item_id = _ktd_item_identity(item)
        serial_key = _normalize_key(_safe_text(item.get("physical_serial_no")))
        if item_id in used_item_ids:
            continue
        if serial_key and serial_key in used_serials:
            continue
        if _normalize_key(item_part_no) not in ikame_normlar:
            continue
        serial_no = _safe_text(item.get("physical_serial_no"))
        if serial_no:
            return {
                "status": "substitute_serial",
                "serial_no": serial_no,
                "revision": _safe_text(item.get("physical_revision")),
                "source_part_no": item_part_no,
            }

    return {
        "status": "missing_serial",
        "serial_no": "",
        "revision": "",
        "source_part_no": "",
    }

def build_conversion_row(template_item, match_result, quantity_index, quantity_mode):
    """KKL çıktısı için normalize bir dönüşüm satırı üretir."""
    template_item = template_item or {}
    match_result = match_result or {}

    selected_match = match_result.get("selected_match") or {}
    serial_resolution = match_result.get("serial_resolution") or {}

    part_no = _safe_text(selected_match.get("part_no")) or _safe_text(
        template_item.get("part_no") or template_item.get("parca_no")
    )
    part_name_tr = _safe_text(selected_match.get("part_name_tr")) or _safe_text(
        template_item.get("part_name_tr") or template_item.get("parca_tr")
    )
    part_name_en = _safe_text(selected_match.get("part_name_en")) or _safe_text(
        template_item.get("part_name_en") or template_item.get("parca_en")
    )

    return {
        "part_no": part_no,
        "part_name_tr": part_name_tr,
        "part_name_en": part_name_en,
        "quantity": 1,
        "unit": _safe_text(template_item.get("unit") or template_item.get("birim") or "Adet"),
        "physical_serial_no": _safe_text(serial_resolution.get("serial_no")),
        "physical_revision": _safe_text(serial_resolution.get("revision")),
        "manufacturer_code": _safe_text(selected_match.get("manufacturer_code")),
        "nsn": _safe_text(selected_match.get("nsn")) or "-",
        "match_type": _safe_text(match_result.get("match_type")) or "none",
        "serial_status": _safe_text(serial_resolution.get("status")) or "missing_serial",
        "source_part_no": _safe_text(serial_resolution.get("source_part_no")),
        "quantity_index": int(quantity_index or 0),
        "quantity_mode": _safe_text(quantity_mode) or "bagimli",
    }


def _style_snap(cell):
    return {
        "font": copy.copy(cell.font),
        "fill": copy.copy(cell.fill),
        "border": copy.copy(cell.border),
        "alignment": copy.copy(cell.alignment),
        "number_format": cell.number_format,
    }

def _uygula_stil(cell, s):
    cell.font = copy.copy(s["font"])
    cell.fill = copy.copy(s["fill"])
    cell.border = copy.copy(s["border"])
    cell.alignment = copy.copy(s["alignment"])
    cell.number_format = s.get("number_format") or "General"

def _iconset_rule(icon_set_name, cfvo_list, show_value=False, priority=1):
    cfvos = []
    for fo_type, fo_val in cfvo_list:
        fo = FormatObject(type=fo_type, val=fo_val)
        cfvos.append(fo)
    icon_set = IconSet(iconSet=icon_set_name, showValue=show_value, cfvo=cfvos)
    return Rule(type="iconSet", priority=priority, iconSet=icon_set)

def _cf_renk_rule(formula, argb, priority=1):
    from openpyxl.styles.differential import DifferentialStyle
    fill = PatternFill(patternType="solid", fgColor=argb, bgColor=argb)
    dxf = DifferentialStyle(fill=fill)
    return Rule(type="expression", formula=[formula], dxf=dxf, priority=priority)

def cf_ekle(ws, n, data_first):
    last = data_first + n - 1
    b_col = get_column_letter(2)
    o_col = get_column_letter(15)
    p_col = get_column_letter(16)
    q_col = get_column_letter(17)
    ws.conditional_formatting.add(
        f"{o_col}{data_first}:{o_col}{last}",
        _iconset_rule("3Symbols2", [("num", 0.0), ("num", 0.5), ("num", 1.0)], show_value=False, priority=1)
    )
    ws.conditional_formatting.add(
        f"{p_col}{data_first}:{p_col}{last}",
        _iconset_rule("3Symbols2", [("num", 0.0), ("num", 0.5), ("num", 1.0)], show_value=False, priority=1)
    )
    dv_q = DataValidation(type="list", formula1="Parametreler!$A$1:$A$13", allow_blank=True, showDropDown=False, sqref=f"{q_col}{data_first}:{q_col}{last}")
    ws.add_data_validation(dv_q)
    dv_b = DataValidation(type="list", formula1='"Evet,Hayır"', allow_blank=True, showDropDown=False, sqref=f"{b_col}{data_first}:{b_col}{last}")
    ws.add_data_validation(dv_b)
    q_range = f"B{data_first}:R{last}"
    priority = 3
    for deger, argb in Q_CF_RENK.items():
        formula = f'${q_col}{data_first}="{deger}"'
        ws.conditional_formatting.add(q_range, _cf_renk_rule(formula, argb, priority=priority))
        priority += 52

def _seri_cozum_uygula(parcalar, ktd_col_map, seri_col, kuyruk_ad, cakisma_map):
    """
    Çakışan seri no'ları otomatik seriNo_kuyrukNo formatına çevirir.
    cakisma_map: {(parca_no_norm, seri_no_norm): True}
    """
    if not cakisma_map or parcalar is None or parcalar.empty:
        return parcalar

    parca_no_col = None
    for baslik, idx in ktd_col_map.items():
        if "parça no" in baslik.lower() and "ref" not in baslik.lower():
            parca_no_col = idx
            break

    if seri_col is None:
        return parcalar

    df = parcalar.copy()
    for row_idx in df.index:
        sno_val = str(df.at[row_idx, df.columns[seri_col]]).strip()
        if not sno_val or sno_val in ("nan", ""):
            continue
        pno_val = ""
        if parca_no_col is not None:
            pno_val = str(df.at[row_idx, df.columns[parca_no_col]]).strip()
        key = (_normalize_key(pno_val), _normalize_key(sno_val))
        if key in cakisma_map:
            df.at[row_idx, df.columns[seri_col]] = f"{sno_val}_{kuyruk_ad}"

    return df


# ════════════════════════════════════════════════════════
#  [YENİ v4.1] ŞABLON KAYIT SİSTEMİ — Backend
# ════════════════════════════════════════════════════════


def _embedded_output_workbook():
    return load_workbook(BytesIO(base64.b64decode(OUTPUT_TEMPLATE_B64)))

def output_snapshot():
    wb = _embedded_output_workbook()
    ws = wb.active
    DATA_FIRST = 5
    FOOTER_FIRST = DATA_FIRST + 1
    for row_t in ws.iter_rows(min_row=DATA_FIRST + 1, max_row=ws.max_row):
        for cell in row_t:
            if cell.value and "NOT:" in str(cell.value):
                FOOTER_FIRST = cell.row
                break
        else:
            continue
        break

    snap = {
        "title": ws.title,
        "kkl_col_map": {},
        "if_formulas": {},
        "data_styles": {},
        "data_height": ws.row_dimensions[DATA_FIRST].height or 24.75,
        "footer_rows": [],
        "footer_merges": [],
        "footer_first": FOOTER_FIRST,
    }
    for row_t in ws.iter_rows(min_row=4, max_row=4):
        for cell in row_t:
            if cell.value:
                key = str(cell.value).strip()
                snap["kkl_col_map"][key] = cell.column
                snap["kkl_col_map"][key.replace("\n", " ")] = cell.column

    for row_t in ws.iter_rows(min_row=DATA_FIRST, max_row=DATA_FIRST):
        for cell in row_t:
            if 2 <= cell.column <= 18:
                snap["data_styles"][cell.column] = _style_snap(cell)
            if cell.value and str(cell.value).startswith("="):
                tpl = re.sub(r"(?<=[A-Z])" + str(DATA_FIRST) + r"(?=[^0-9]|$)", "%ROW%", str(cell.value))
                snap["if_formulas"][cell.column] = tpl

    for r in range(FOOTER_FIRST, ws.max_row + 1):
        cells_snap = []
        for cell in ws[r]:
            if cell.column <= 20:
                cells_snap.append({"col": cell.column, "value": cell.value, **_style_snap(cell)})
        snap["footer_rows"].append({
            "height": ws.row_dimensions[r].height or 15.0,
            "cells": cells_snap,
        })

    for mc in ws.merged_cells.ranges:
        if mc.min_row >= FOOTER_FIRST:
            snap["footer_merges"].append({
                "offset_min": mc.min_row - FOOTER_FIRST,
                "offset_max": mc.max_row - FOOTER_FIRST,
                "min_col": mc.min_col,
                "max_col": mc.max_col,
            })
    wb.close()
    return snap

def _row_val(row, ktd_col_map, ad):
    idx = ktd_col_map.get(ad)
    if idx is None or idx >= len(row):
        return ""
    return _safe_text(row.iloc[idx])

def _match_template_to_ktd(template_part, parcalar, ktd_col_map, nk_cache=None, cfg=None):
    pno = _normalize_key(template_part.get("parca_no", ""))
    tr = _normalize_key(template_part.get("parca_tr", ""))
    en = _normalize_key(template_part.get("parca_en", ""))
    exact = []
    ikame = []
    fallback = []
    ikame_norm = {_normalize_key(x) for x in ikame_adaylari_getir(cfg or {}, template_part.get("parca_no", ""))}

    if nk_cache is None:
        nk_cache = {}

    for idx, row in parcalar.iterrows():
        def getnk(ad, suffix):
            key = (idx, suffix)
            if key not in nk_cache:
                nk_cache[key] = _normalize_key(_row_val(row, ktd_col_map, ad))
            return nk_cache[key]

        row_pno = getnk("Parça No", "pno")
        row_tr = getnk("Parça Adı (Türkçe)", "tr")
        row_en = getnk("Parça Adı (İngilizce)", "en")
        if pno and row_pno == pno:
            exact.append(row)
        elif ikame_norm and row_pno in ikame_norm:
            ikame.append(row)
        elif (tr and row_tr == tr) or (en and row_en == en):
            fallback.append(row)
    return exact or ikame or fallback


# ═══════════════════════════════════════════════════════════════
#  YP / YDT (Yedek Parça / Yer Destek Teçhizatı) yardımcıları
# ═══════════════════════════════════════════════════════════════

def _yp_ydt_val_yorumla(val, tartismalı_kararlar=None):
    """
    KTD seri sütunundaki değeri yorumlar:
      - Boş / nan              → ("bos", 0, "")
      - Ondalıklı sayı (45,5)  → ("adet", float, "")  ← miktar (seri no hiçbir zaman ondalık olmaz)
      - Tam sayı, 1-3 hane    → ("adet", int, "")     ← miktar
      - Tam sayı, 5+ hane     → ("seri", 1, val)       ← seri no
      - Tam sayı, 4 hane      → tartismalı_kararlar'a bak:
            "adet" → ("adet", int, "")
            "seri" → ("seri", 1, val)
            yoksa  → ("belirsiz", 0, val)
      - Alfanümerik / metin   → ("seri", 1, val)
    """
    tartismalı_kararlar = tartismalı_kararlar or {}
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "", "-"):
        return ("bos", 0, "")
    # Sayısal mı?
    try:
        f = float(s.replace(",", "."))
        if f < 0:
            return ("seri", 1, s)

        is_integer = (f == int(f))

        if not is_integer:
            # Ondalıklı sayı → her zaman miktar (45,5 ml gibi)
            return ("adet", f, "")

        # Tam sayı — hane sayısına göre karar
        n = int(f)
        digits = len(str(n))
        if digits == 4:
            karar = tartismalı_kararlar.get(s, tartismalı_kararlar.get(str(n), ""))
            if karar == "adet":
                return ("adet", n, "")
            elif karar == "seri":
                return ("seri", 1, s)
            else:
                return ("belirsiz", 0, s)
        elif digits <= 3:
            return ("adet", max(1, n), "")
        else:  # 5+ hane → seri no
            return ("seri", 1, s)
    except (ValueError, TypeError):
        pass
    # Metin / alfanümerik → seri no
    return ("seri", 1, s)


def _yp_ydt_tartismalı_bul(parcalar, seri_col):
    """
    Seri sütununda 4 haneli sayılar varsa bunları döner.
    Dönüş: {değer_str: kaç_satırda_geçiyor}
    """
    sonuc = {}
    for _, row in parcalar.iterrows():
        val = _safe_text(row.iloc[seri_col]) if seri_col < len(row) else ""
        tip, _, _ = _yp_ydt_val_yorumla(val)
        if tip == "belirsiz":
            sonuc[val] = sonuc.get(val, 0) + 1
    return sonuc


def veri_hazirla(template_parts, parcalar, ktd_col_map, seri_col, rev_col,
                 cfg=None, miktar_modu="bagimli",
                 sistem_turu=None, tartismalı_kararlar=None):
    """
    GROUP-COLLAPSE + PHYSICAL-FIRST + PHYSICAL-FILL

    1) KTD'de seri dolu fiziksel ürünleri topla
    2) Şablondaki aynı ikame grubuna ait satırları collapse et
    3) Fiziksel ürünleri önce yaz
    4) Eksik slota: fiziksel bulunduysa aynı parçadan boş seri,
       bulunmadıysa canonical şablon parçasından boş seri
    5) Şablonda tanımlı olmayan fiziksel → extra_physical (önizlemede göster, Excel'e yazma)
    """
    cfg = cfg or {}
    tartismalı_kararlar = tartismalı_kararlar or {}
    is_yp_ydt = (sistem_turu == "YP_YDT")
    miktar_modu = "bagimsiz" if str(miktar_modu).strip().lower() == "bagimsiz" else "bagimli"
    is_bagimsiz = miktar_modu == "bagimsiz"

    HDR_PNO   = "Parça No"
    HDR_TR    = "Parça Adı (Türkçe)"
    HDR_EN    = "Parça Adı (İngilizce)"
    HDR_REF   = "Parça No REF"
    HDR_NSN   = "NSN"
    HDR_UNITE = "Ünite Yapısal Altı"

    # ── 1. Fiziksel ürünleri çıkar ──
    physical_items = []
    seen_uids = set()
    for ridx, row in parcalar.iterrows():
        raw_val = _safe_text(row.iloc[seri_col]) if seri_col < len(row) else ""

        if is_yp_ydt:
            tip, adet_yp, seri_yp = _yp_ydt_val_yorumla(raw_val, tartismalı_kararlar)
            if tip == "bos" or tip == "belirsiz":
                continue
            seri  = seri_yp
            adet  = adet_yp
        else:
            seri = raw_val
            adet = 1
            if not seri or seri.lower() in ("nan", ""):
                continue

        pno = _row_val(row, ktd_col_map, HDR_PNO)
        if not pno:
            continue
        pno_norm = _normalize_key(pno)
        grp_obj = _ikame_grubu_bul(cfg, pno)
        if grp_obj:
            grp_parts = {_normalize_key(x) for x in grp_obj.get("parcalar", [])}
        else:
            grp_parts = {pno_norm}
        uid = f"{pno_norm}|{_normalize_key(seri) if seri else str(adet)}|{ridx}"
        if uid in seen_uids:
            continue
        seen_uids.add(uid)
        _nsn_raw = _temizle(_row_val(row, ktd_col_map, HDR_NSN))
        _mfr_raw = _temizle(_row_val(row, ktd_col_map, HDR_REF))
        if not _nsn_raw or not _mfr_raw:
            _urun_cfg = next(
                (u for u in (cfg.get("urunler") or [])
                 if _safe_text(u.get("parca_no")).strip() == pno),
                None
            )
            if _urun_cfg:
                if not _nsn_raw:
                    _nsn_raw = _safe_text(_urun_cfg.get("nsn"))
                if not _mfr_raw:
                    _mfr_raw = _safe_text(_urun_cfg.get("uretici_kodu"))
        _unit_raw = next(
            (_safe_text(u.get("birim")) for u in (cfg.get("urunler") or [])
             if _normalize_key(u.get("parca_no", "")) == pno_norm
             and _safe_text(u.get("birim")).strip()),
            None
        ) or "Adet"
        physical_items.append({
            "ridx": ridx, "part_no": pno, "pno_norm": pno_norm,
            "part_en":  _temizle(_row_val(row, ktd_col_map, HDR_EN)),
            "part_tr":  _temizle(_row_val(row, ktd_col_map, HDR_TR)),
            "nsn":      _nsn_raw,
            "mfr":      _mfr_raw,
            "unite":    _row_val(row, ktd_col_map, HDR_UNITE),
            "seri": seri,
            "adet": adet,
            "rev":  _safe_text(row.iloc[rev_col]) if (rev_col is not None and rev_col < len(row)) else "",
            "unit": _unit_raw,
            "grp_parts": grp_parts,
        })

    # ── 2. Şablon satırlarını grup bazında collapse et ──
    groups  = []
    sig_map = {}
    for tpl in (template_parts or []):
        pno = _safe_text(tpl.get("parca_no", ""))
        if not pno:
            continue
        pno_norm = _normalize_key(pno)
        ikameler = ikame_adaylari_getir(cfg, pno)
        accepted = {pno_norm} | {_normalize_key(x) for x in ikameler}
        sig = "|".join(sorted(accepted))
        try:
            qty = max(1, int(float(str(tpl.get("miktar", 1) or 1).replace(",", "."))))
        except Exception:
            qty = 1
        if is_bagimsiz:
            qty = 1
        if sig not in sig_map:
            sig_map[sig] = len(groups)
            groups.append({
                "sig": sig, "req_qty": 0, "canonical": dict(tpl),
                "accepted": accepted, "assigned": [],
                "part_uid": f"{tpl.get('parca_no','')}|{tpl.get('parca_tr','')}|{tpl.get('parca_en','')}|{tpl.get('satir_no','')}",
            })
        groups[sig_map[sig]]["req_qty"] += qty

    # ── 3. Fiziksel ürünleri gruplara ata ──
    extras = []
    for item in physical_items:
        matched = False
        for grp in groups:
            if item["pno_norm"] in grp["accepted"]:
                if is_bagimsiz or len(grp["assigned"]) < grp["req_qty"]:
                    grp["assigned"].append(item)
                    matched = True
                    break
        if not matched:
            extras.append(item)

    # ── 4. Satırları üret ──
    rows = []
    KEY_TURU   = "Türü"
    KEY_EN     = "Parça Adı-EN"
    KEY_TR     = "Parça Adı-TR"
    KEY_PNO    = "Parça No"
    KEY_URT    = "Üretici Kodu"
    KEY_ENGEL  = "Konfigürasyon Onayına Engel Durumu"
    KEY_ENGELD = "Konfigürasyon Onayına Engel Durumu Detay / Açıklama"

    for grp in groups:
        canon    = grp["canonical"]
        assigned = grp["assigned"]
        req_qty  = grp["req_qty"]
        n_phys   = len(assigned)
        part_uid = grp["part_uid"]
        canon_pno = _safe_text(canon.get("parca_no", ""))

        if is_bagimsiz and not assigned:
            continue

        # Seri dolu satırlar
        for item in assigned:
            mt = "direct" if item["pno_norm"] == _normalize_key(canon_pno) else "substitute"
            _item_adet = item.get("adet", 1) if is_yp_ydt else 1
            _qmode = "YP_YDT" if is_yp_ydt else miktar_modu
            # Birim: önce ürün kartından (cfg["urunler"]), yoksa şablon satırından
            _urun_birim = next(
                (_safe_text(u.get("birim")) for u in (cfg.get("urunler") or [])
                 if _normalize_key(u.get("parca_no", "")) == _normalize_key(item["part_no"])
                 and _safe_text(u.get("birim")).strip()),
                None
            ) or canon.get("birim", "") or "Adet"
            rows.append({
                KEY_TURU: "",
                KEY_EN: _temizle(item["part_en"] or canon.get("parca_en", "")),
                KEY_TR: _temizle(item["part_tr"] or canon.get("parca_tr", "")),
                KEY_PNO: item["part_no"],
                KEY_URT: _temizle(item["mfr"] or canon.get("manufacturer_code", "")),
                "NSN": _temizle(item["nsn"] or canon.get("nsn", "")),
                "Adet": _item_adet, "Birim": _urun_birim,
                "Fiziki Seri No": item["seri"],
                "Fiziki Revizyon": item["rev"],
                "Sistem Seri No": "", "Sistem Revizyon": "",
                KEY_ENGEL: "Ünite Yapısal Altı" if item["unite"].strip().lower() in ("evet","yes","e","1","true") else "",
                KEY_ENGELD: "",
                "__matched_count": n_phys, "__expected_qty": req_qty,
                "__template_part_no": canon_pno, "__part_uid": part_uid,
                "__quantity_mode": _qmode,
                "match_type": mt,
                "serial_status": "direct_serial" if mt == "direct" else "substitute_serial",
            })

        # Eksik slotları tamamla (bagimli)
        if not is_bagimsiz:
            missing = max(0, req_qty - n_phys)
            if missing > 0:
                if assigned:
                    fill = assigned[-1]
                    f_pno  = fill["part_no"]
                    f_en   = _temizle(fill["part_en"] or canon.get("parca_en", ""))
                    f_tr   = _temizle(fill["part_tr"] or canon.get("parca_tr", ""))
                    f_nsn  = _temizle(fill["nsn"] or canon.get("nsn", ""))
                    f_mfr  = _temizle(fill["mfr"] or canon.get("manufacturer_code", ""))
                else:
                    f_pno  = canon_pno
                    f_en   = _temizle(canon.get("parca_en", ""))
                    f_tr   = _temizle(canon.get("parca_tr", ""))
                    f_nsn  = _temizle(canon.get("nsn", ""))
                    f_mfr  = _temizle(canon.get("manufacturer_code", ""))
                    # cfg["urunler"]'dan NSN / Üretici Kodu fallback (şablon boşsa)
                    if (not f_nsn or not f_mfr) and canon_pno:
                        _urun_canon = next(
                            (u for u in (cfg.get("urunler") or [])
                             if _normalize_key(u.get("parca_no", "")) == _normalize_key(canon_pno)),
                            None
                        )
                        if _urun_canon:
                            if not f_nsn:
                                f_nsn = _safe_text(_urun_canon.get("nsn"))
                            if not f_mfr:
                                f_mfr = _safe_text(_urun_canon.get("uretici_kodu"))
                # Eksik slot için birim: ürün kartından veya şablondan
                f_pno_birim_ref = f_pno if f_pno else canon_pno
                _missing_birim = next(
                    (_safe_text(u.get("birim")) for u in (cfg.get("urunler") or [])
                     if _normalize_key(u.get("parca_no", "")) == _normalize_key(f_pno_birim_ref)
                     and _safe_text(u.get("birim")).strip()),
                    None
                ) or canon.get("birim", "") or "Adet"
                for _ in range(missing):
                    rows.append({
                        KEY_TURU: "",
                        KEY_EN: f_en, KEY_TR: f_tr, KEY_PNO: f_pno,
                        KEY_URT: f_mfr,
                        "NSN": f_nsn,
                        "Adet": 1, "Birim": _missing_birim,
                        "Fiziki Seri No": "", "Fiziki Revizyon": "",
                        "Sistem Seri No": "", "Sistem Revizyon": "",
                        KEY_ENGEL: "", KEY_ENGELD: "",
                        "__matched_count": n_phys, "__expected_qty": req_qty,
                        "__template_part_no": canon_pno, "__part_uid": part_uid,
                        "__quantity_mode": "YP_YDT" if is_yp_ydt else miktar_modu,
                        "match_type": "none",
                        "serial_status": "missing_serial",
                    })

    # Extra physical (şablonda tanımlı değil) → önizlemeye ekle, Excel'e yazma
    for item in extras:
        _extra_birim = next(
            (_safe_text(u.get("birim")) for u in (cfg.get("urunler") or [])
             if _normalize_key(u.get("parca_no", "")) == _normalize_key(item["part_no"])
             and _safe_text(u.get("birim")).strip()),
            None
        ) or "Adet"
        rows.append({
            KEY_TURU: "",
            KEY_EN: item["part_en"], KEY_TR: item["part_tr"],
            KEY_PNO: item["part_no"],
            KEY_URT: item["mfr"],
            "NSN": _temizle(item["nsn"]),
            "Adet": 1, "Birim": _extra_birim,
            "Fiziki Seri No": item["seri"],
            "Fiziki Revizyon": item["rev"],
            "Sistem Seri No": "", "Sistem Revizyon": "",
            KEY_ENGEL:  "Bu parça bu şablonda tanımlı değil.",
            KEY_ENGELD: f"Fiziksel takılı ama şablon dışı: {item['part_no']}",
            "__matched_count": 1, "__expected_qty": 0,
            "__template_part_no": "", "__part_uid": f"__extra__{item['part_no']}",
            "__quantity_mode": miktar_modu,
            "match_type": "extra_physical",
            "serial_status": "extra_physical",
        })

    for i, row in enumerate(rows, 1):
        row["No_"] = i
    return rows


def uretim_istatistikleri(veri_listesi):
    toplam = len(veri_listesi)
    seri_dolu = sum(1 for r in veri_listesi if _safe_text(r.get("Fiziki Seri No")))
    rev_dolu = sum(1 for r in veri_listesi if _safe_text(r.get("Fiziki Revizyon")))
    unite_alti = sum(1 for r in veri_listesi if _safe_text(r.get("Konfigürasyon Onayına Engel Durumu")) == "Ünite Yapısal Altı")
    eslesmeyen = sum(1 for r in veri_listesi if not _safe_text(r.get("Üretici Kodu")) and (r.get("NSN") in ("", "-")))
    return {
        "toplam": toplam,
        "seri_dolu": seri_dolu,
        "rev_dolu": rev_dolu,
        "unite_alti": unite_alti,
        "eslesmeyen": eslesmeyen,
    }


def kkl_olustur(cikti_yolu, baslik, kuyruk, veri_listesi, ust_baslik=None):
    out_dir = os.path.dirname(cikti_yolu)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    wb = _embedded_output_workbook()
    ws = wb.active
    ws.title = re.sub(r'[/\\?*:\[\]]', '-', kuyruk)[:31]

    # B3 hücresi: Platform | Kuyruk | Sistem | Tip  (kuyruk no dahil)
    ws["B3"] = baslik

    # Print header: sol=-HİZMETE ÖZEL-, orta=üst başlık kuyruk no'suz (bold), sağ=R000 + tarih
    tarih_str = datetime.now().strftime("%d-%m-%Y")
    ws.oddHeader.left.text   = "-HİZMETE ÖZEL-"
    ws.oddHeader.left.size   = 12
    ws.oddHeader.center.text = f"&B{ust_baslik if ust_baslik else baslik}"
    ws.oddHeader.center.size = 12
    ws.oddHeader.right.text  = f"R000\n{tarih_str}"
    ws.oddHeader.right.size  = 12

    # Print footer: sol=-HİZMETE ÖZEL-, orta=belge no, sağ=sayfa no
    ws.oddFooter.left.text   = "-HİZMETE ÖZEL-"
    ws.oddFooter.center.text = "BM-SS-XX-SS-00XX"
    ws.oddFooter.right.text  = "&P/&N"

    snap = output_snapshot()

    DATA_FIRST = 5
    FOOTER_FIRST = snap["footer_first"]

    for mc in list(ws.merged_cells.ranges):
        if mc.min_row >= FOOTER_FIRST:
            ws.unmerge_cells(str(mc))

    if ws.max_row >= DATA_FIRST:
        ws.delete_rows(DATA_FIRST, ws.max_row - DATA_FIRST + 1)

    # extra_physical satırları Excel çıktısına YAZILMAZ
    veri_listesi_filtered = [v for v in veri_listesi if v.get("match_type") != "extra_physical"]
    n = len(veri_listesi_filtered)
    FOOTER_START = DATA_FIRST + n
    cm = snap["kkl_col_map"]

    for i, veri in enumerate(veri_listesi_filtered):
        r = DATA_FIRST + i
        ws.row_dimensions[r].height = snap["data_height"]
        for col_idx, stil in snap["data_styles"].items():
            _uygula_stil(ws.cell(row=r, column=col_idx), stil)
        for col_idx, ftpl in snap["if_formulas"].items():
            ws.cell(row=r, column=col_idx).value = ftpl.replace("%ROW%", str(r))
        for alan, val in veri.items():
            c = cm.get(alan) or cm.get(str(alan).replace("\n", " "))
            if c:
                # Placeholder değerleri Excel hücresine boş yaz
                if isinstance(val, str):
                    val = _temizle(val) if alan not in ("No_", "Adet", "Birim") else val
                ws.cell(row=r, column=c).value = val

    for fi, fr in enumerate(snap["footer_rows"]):
        r = FOOTER_START + fi
        ws.row_dimensions[r].height = fr["height"]
        for cs in fr["cells"]:
            cell = ws.cell(row=r, column=cs["col"])
            cell.value = cs["value"]
            _uygula_stil(cell, cs)

    for mc in snap["footer_merges"]:
        ws.merge_cells(
            start_row=FOOTER_START + mc["offset_min"],
            end_row=FOOTER_START + mc["offset_max"],
            start_column=mc["min_col"],
            end_column=mc["max_col"])

    ws.conditional_formatting._cf_rules.clear()
    if getattr(ws, "data_validations", None):
        ws.data_validations.dataValidation.clear()
    if n > 0:
        cf_ekle(ws, n, DATA_FIRST)

    if "Parametreler" not in wb.sheetnames:
        ws_p = wb.create_sheet("Parametreler")
        for idx, p in enumerate(PARAMETRELER, 1):
            ws_p.cell(row=idx, column=1).value = p
    wb["Parametreler"].sheet_state = "hidden"

    wb.save(cikti_yolu)
    return n

# ════════════════════════════════════════════════════════
