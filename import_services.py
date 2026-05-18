import os
import re
import unicodedata
from openpyxl import load_workbook

from core_utils import _safe_text, _normalize_key, _tr_norm, header_normalize
from config_store import cfg_oku, cfg_kaydet, urun_ekle_veya_guncelle, sablon_id_uret

URUN_IMPORT_SHEET_ALIASES = {"urunler", "urun", "products"}
IKAME_IMPORT_SHEET_ALIASES = {"ikame gruplari", "ikame_gruplari", "ikame-gruplari", "ikamegruplari", "groups"}

URUN_IMPORT_COLUMN_ALIASES = {
    "parca_no": {"parca no", "parca_no", "parca-no", "parca.no", "parcano"},
    "parca_adi_tr": {"parca adi tr", "parca_adi_tr", "parca-adi-tr", "parca.adi.tr", "parca adi turkce"},
    "parca_adi_en": {"parca adi en", "parca_adi_en", "parca-adi-en", "parca.adi.en", "parca adi ingilizce"},
    "nsn": {"nsn"},
    "uretici_kodu": {"uretici kodu", "uretici_kodu", "uretici-kodu", "uretici.kodu", "parca no ref"},
    "birim": {"birim", "b i r i m", "unit", "olcu birimi", "olcu_birimi"},
}

IKAME_IMPORT_COLUMN_ALIASES = {
    "grup_adi": {"grup adi", "grup_adi", "grup-adi", "grup.adi", "group name", "group_name"},
    "parca_no": {"parca no", "parca_no", "parca-no", "parca.no", "parcano"},
}


def _excel_import_key(value):
    s = header_normalize(value)
    if not s:
        return ""
    s = s.replace("\u0131", "i").replace("\u0130", "i")
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[^a-z0-9]+", " ", s.lower())
    return re.sub(r"\s+", " ", s).strip()


def _find_excel_sheet_by_aliases(wb, aliases):
    hedefler = {_excel_import_key(x) for x in aliases if _excel_import_key(x)}
    for ws in wb.worksheets:
        if _excel_import_key(ws.title) in hedefler:
            return ws
    return None


def _map_excel_import_columns(ws, header_row, alias_map):
    col_map = {}
    alias_keys = {field: {_excel_import_key(a) for a in aliases} for field, aliases in alias_map.items()}
    for c in range(1, ws.max_column + 1):
        key = _excel_import_key(ws.cell(header_row, c).value)
        if not key:
            continue
        for field, aliases in alias_keys.items():
            if key in aliases and field not in col_map:
                col_map[field] = c
                break
    return col_map


def _find_excel_import_header_row(ws, alias_map, required_fields, max_scan_row=15):
    best_row = None
    best_score = -1
    for r in range(1, min(ws.max_row, max_scan_row) + 1):
        col_map = _map_excel_import_columns(ws, r, alias_map)
        score = len(col_map)
        if score > best_score:
            best_score = score
            best_row = r
    if not best_row:
        return None, {}
    col_map = _map_excel_import_columns(ws, best_row, alias_map)
    return best_row, col_map


def _preview_urunler_import_from_workbook(wb):
    result = {
        "success": True,
        "warnings": [],
        "errors": [],
        "stats": {"processed": 0, "created": 0, "updated": 0, "skipped": 0},
        "rows": [],
    }
    ws = _find_excel_sheet_by_aliases(wb, URUN_IMPORT_SHEET_ALIASES)
    if ws is None:
        result["success"] = False
        result["errors"].append("Excel dosyasinda 'urunler' sheet'i bulunamadi.")
        return result
    header_row, col_map = _find_excel_import_header_row(ws, URUN_IMPORT_COLUMN_ALIASES, ["parca_no"])
    if not header_row:
        result["success"] = False
        result["errors"].append("Urunler sheet'inde header satiri bulunamadi.")
        return result
    if "parca_no" not in col_map:
        result["success"] = False
        result["errors"].append("Urunler sheet'inde zorunlu 'parca_no' kolonu bulunamadi.")
        return result
    for r in range(header_row + 1, ws.max_row + 1):
        row_raw = {field: _safe_text(ws.cell(r, c).value) for field, c in col_map.items()}
        if not any(_safe_text(v) for v in row_raw.values()):
            continue
        result["stats"]["processed"] += 1
        parca_no = _safe_text(row_raw.get("parca_no"))
        if not parca_no:
            result["warnings"].append(f"Urunler satir {r}: parca_no bos, satir atlandi.")
            result["stats"]["skipped"] += 1
            continue
        ad_tr = _safe_text(row_raw.get("parca_adi_tr"))
        ad_en = _safe_text(row_raw.get("parca_adi_en"))
        if not ad_tr and ad_en:
            ad_tr = ad_en
            result["warnings"].append(f"Urunler satir {r}: parca_adi_tr bos, parca_adi_en kullanildi.")
        elif not ad_en and ad_tr:
            ad_en = ad_tr
            result["warnings"].append(f"Urunler satir {r}: parca_adi_en bos, parca_adi_tr kullanildi.")
        elif not ad_tr and not ad_en:
            ad_tr = parca_no
            ad_en = parca_no
            result["warnings"].append(f"Urunler satir {r}: ad tr/en bos, parca_no fallback kullanildi.")
        result["rows"].append({
            "parca_no": parca_no,
            "ad_tr": ad_tr,
            "ad_en": ad_en,
            "nsn": _safe_text(row_raw.get("nsn")),
            "uretici_kodu": _safe_text(row_raw.get("uretici_kodu")),
            "birim": _safe_text(row_raw.get("birim")) or "Adet",
            "excel_satir": r,
        })
    return result


def _preview_ikame_gruplari_import_from_workbook(wb):
    result = {
        "success": True,
        "warnings": [],
        "errors": [],
        "stats": {"processed": 0, "created": 0, "updated": 0, "skipped": 0},
        "rows": [],
    }
    ws = _find_excel_sheet_by_aliases(wb, IKAME_IMPORT_SHEET_ALIASES)
    if ws is None:
        result["success"] = False
        result["errors"].append("Excel dosyasinda 'ikame_gruplari' sheet'i bulunamadi.")
        return result
    header_row, col_map = _find_excel_import_header_row(ws, IKAME_IMPORT_COLUMN_ALIASES, ["grup_adi", "parca_no"])
    if not header_row:
        result["success"] = False
        result["errors"].append("Ikame gruplari sheet'inde header satiri bulunamadi.")
        return result
    eksik = [x for x in ("grup_adi", "parca_no") if x not in col_map]
    if eksik:
        result["success"] = False
        result["errors"].append("Ikame gruplari sheet'inde eksik kolonlar: " + ", ".join(eksik))
        return result
    for r in range(header_row + 1, ws.max_row + 1):
        row_raw = {field: _safe_text(ws.cell(r, c).value) for field, c in col_map.items()}
        if not any(_safe_text(v) for v in row_raw.values()):
            continue
        result["stats"]["processed"] += 1
        grup_adi = _safe_text(row_raw.get("grup_adi"))
        parca_no = _safe_text(row_raw.get("parca_no"))
        if not grup_adi or not parca_no:
            eksik_alan = []
            if not grup_adi:
                eksik_alan.append("grup_adi")
            if not parca_no:
                eksik_alan.append("parca_no")
            result["warnings"].append(f"Ikame satir {r}: {', '.join(eksik_alan)} bos, satir atlandi.")
            result["stats"]["skipped"] += 1
            continue
        result["rows"].append({"grup_adi": grup_adi, "parca_no": parca_no, "excel_satir": r})
    return result


def _apply_urunler_import(cfg, preview_result):
    result = {
        "success": not bool(preview_result.get("errors")),
        "warnings": list(preview_result.get("warnings") or []),
        "errors": list(preview_result.get("errors") or []),
        "stats": {"processed": 0, "created": 0, "updated": 0, "skipped": 0},
    }
    if result["errors"]:
        return result, False
    changed = False
    for row in preview_result.get("rows", []):
        result["stats"]["processed"] += 1
        try:
            yeni, _urun = urun_ekle_veya_guncelle(
                cfg, row["parca_no"], row["ad_tr"], row["ad_en"],
                nsn=row.get("nsn", ""), uretici_kodu=row.get("uretici_kodu", ""),
                birim=row.get("birim", "Adet") or "Adet",
                save_cfg=False)
            if yeni:
                result["stats"]["created"] += 1
            else:
                result["stats"]["updated"] += 1
            changed = True
        except Exception as e:
            result["errors"].append(f"Urun {row.get('parca_no','')}: {e}")
            result["stats"]["skipped"] += 1
    result["success"] = not bool(result["errors"])
    return result, changed


def _apply_ikame_gruplari_import(cfg, preview_result):
    result = {
        "success": not bool(preview_result.get("errors")),
        "warnings": list(preview_result.get("warnings") or []),
        "errors": list(preview_result.get("errors") or []),
        "stats": {"processed": 0, "created": 0, "updated": 0, "skipped": 0},
    }
    if result["errors"]:
        return result, False
    changed = False
    for row in preview_result.get("rows", []):
        result["stats"]["processed"] += 1
        grup_adi = row["grup_adi"]
        parca_no = row["parca_no"]
        grup = next((g for g in cfg.get("ikame_gruplari", [])
                     if _tr_norm(g.get("ad", "")) == _tr_norm(grup_adi)), None)
        created_now = False
        if grup is None:
            grup = {"id": sablon_id_uret(), "ad": grup_adi, "parcalar": [], "aktif": True}
            cfg.setdefault("ikame_gruplari", []).append(grup)
            created_now = True
        else:
            grup["aktif"] = True
        nk = _normalize_key(parca_no)
        conflict = None
        for g in cfg.get("ikame_gruplari", []):
            if g is grup or not g.get("aktif", True):
                continue
            if any(_normalize_key(x) == nk for x in g.get("parcalar", [])):
                conflict = g
                break
        if conflict:
            result["warnings"].append(
                f"Ikame grup '{grup_adi}': {parca_no} zaten '{conflict.get('ad','')}' grubunda, atlandi."
            )
            result["stats"]["skipped"] += 1
            if created_now and not grup.get("parcalar"):
                cfg["ikame_gruplari"] = [g for g in cfg.get("ikame_gruplari", []) if g is not grup]
            continue
        if any(_normalize_key(x) == nk for x in grup.get("parcalar", [])):
            result["warnings"].append(f"Ikame grup '{grup_adi}': {parca_no} zaten grupta var, atlandi.")
            result["stats"]["skipped"] += 1
            continue
        grup.setdefault("parcalar", []).append(parca_no)
        if created_now:
            result["stats"]["created"] += 1
        else:
            result["stats"]["updated"] += 1
        changed = True
    result["success"] = not bool(result["errors"])
    return result, changed


def _preview_urun_ve_ikame_from_excel(file_path):
    result = {
        "success": True,
        "errors": [],
        "warnings": [],
        "products_result": None,
        "groups_result": None,
        "summary": {},
    }
    if not file_path or not os.path.isfile(file_path):
        result["success"] = False
        result["errors"].append("Excel dosyasi bulunamadi veya yol bos.")
        return result
    wb = None
    try:
        wb = load_workbook(file_path, data_only=True)
        result["products_result"] = _preview_urunler_import_from_workbook(wb)
        result["groups_result"] = _preview_ikame_gruplari_import_from_workbook(wb)
        result["warnings"] = list(result["products_result"].get("warnings") or []) + list(result["groups_result"].get("warnings") or [])
        result["errors"] = list(result["products_result"].get("errors") or []) + list(result["groups_result"].get("errors") or [])
        result["success"] = not bool(result["errors"])
        result["summary"] = {
            "products_processed": result["products_result"].get("stats", {}).get("processed", 0),
            "groups_processed": result["groups_result"].get("stats", {}).get("processed", 0),
            "warnings": len(result["warnings"]),
            "errors": len(result["errors"]),
        }
        return result
    except Exception as e:
        result["success"] = False
        result["errors"].append(f"Excel okuma hatasi: {e}")
        return result
    finally:
        if wb is not None:
            wb.close()


def import_urunler_from_excel(file_path):
    preview = _preview_urun_ve_ikame_from_excel(file_path)
    products_preview = preview.get("products_result") or {
        "success": False, "warnings": [], "errors": list(preview.get("errors") or []),
        "stats": {"processed": 0, "created": 0, "updated": 0, "skipped": 0}, "rows": []
    }
    cfg = cfg_oku()
    result, changed = _apply_urunler_import(cfg, products_preview)
    if changed:
        cfg_kaydet(cfg)
    return result


def import_ikame_gruplari_from_excel(file_path):
    preview = _preview_urun_ve_ikame_from_excel(file_path)
    groups_preview = preview.get("groups_result") or {
        "success": False, "warnings": [], "errors": list(preview.get("errors") or []),
        "stats": {"processed": 0, "created": 0, "updated": 0, "skipped": 0}, "rows": []
    }
    cfg = cfg_oku()
    result, changed = _apply_ikame_gruplari_import(cfg, groups_preview)
    if changed:
        cfg_kaydet(cfg)
    return result


def import_urun_ve_ikame_from_excel(file_path):
    preview = _preview_urun_ve_ikame_from_excel(file_path)
    if preview.get("errors"):
        return {
            "success": False,
            "products_result": preview.get("products_result") or {
                "success": False, "warnings": [], "errors": list(preview.get("errors") or []),
                "stats": {"processed": 0, "created": 0, "updated": 0, "skipped": 0},
            },
            "groups_result": preview.get("groups_result") or {
                "success": False, "warnings": [], "errors": list(preview.get("errors") or []),
                "stats": {"processed": 0, "created": 0, "updated": 0, "skipped": 0},
            },
            "summary": {
                "warnings": len(preview.get("warnings") or []),
                "errors": len(preview.get("errors") or []),
                "products_changed": 0,
                "groups_changed": 0,
            },
        }
    cfg = cfg_oku()
    products_result, products_changed = _apply_urunler_import(cfg, preview["products_result"])
    groups_result, groups_changed = _apply_ikame_gruplari_import(cfg, preview["groups_result"])
    if products_changed or groups_changed:
        cfg_kaydet(cfg)
    return {
        "success": not bool(products_result.get("errors") or groups_result.get("errors")),
        "products_result": products_result,
        "groups_result": groups_result,
        "summary": {
            "warnings": len((products_result.get("warnings") or [])) + len((groups_result.get("warnings") or [])),
            "errors": len((products_result.get("errors") or [])) + len((groups_result.get("errors") or [])),
            "products_changed": products_result.get("stats", {}).get("created", 0) + products_result.get("stats", {}).get("updated", 0),
            "groups_changed": groups_result.get("stats", {}).get("created", 0) + groups_result.get("stats", {}).get("updated", 0),
        },
    }

