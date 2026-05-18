import os
import re
import shutil
import hashlib
import unicodedata
from datetime import datetime

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font

from core_utils import _safe_text, _normalize_key, _tr_norm, header_normalize, sablon_id_uret, uygulama_klasoru
from config_store import cfg_oku, cfg_kaydet

REFERANS_ZORUNLU_BASLIKLAR = [
    "SATIR NO", "TİP ADI", "PARÇA NO",
    "PARÇA ADI(TR)", "PARÇA ADI (EN)", "MİKTAR",
]
# BİRİM zorunlu değil — şablonda varsa okunur, yoksa "Adet" varsayılır
REFERANS_OPSIYONEL_BASLIKLAR = ["BİRİM"]

def sablon_bul(cfg, platform, sistem, tip):
    """
    Config'den platform+sistem+tip kombinasyonuna uygun aktif şablon kaydını döner.
    Türkçe harf farkı gözetmez (İ/I karışıklığı düzeltildi).
    Eşleşme yoksa None döner.
    """
    p, s, t = _tr_norm(platform), _tr_norm(sistem), _tr_norm(tip)
    for kayit in cfg.get("sablonlar", []):
        if not kayit.get("aktif", True):
            continue
        if (_tr_norm(kayit.get("platform", "")) == p and
                _tr_norm(kayit.get("sistem",   "")) == s and
                _tr_norm(kayit.get("tip",      "")) == t):
            return kayit
    return None


# [YENİ v16] Referans şablon zorunlu sütunları

def _norm_header(v):
    s = _safe_text(v).upper()
    repl = {
        "Ç": "C", "Ğ": "G", "İ": "I", "Ö": "O", "Ş": "S", "Ü": "U",
        "Â": "A", "Î": "I", "Û": "U", "(": " ", ")": " ", "_": " ", "\n": " ",
    }
    for eski, yeni in repl.items():
        s = s.replace(eski, yeni)
    s = re.sub(r"[^A-Z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()
def _find_header_row(ws, required_headers, max_scan_row=10):
    hedef = set(_norm_header(x) for x in required_headers)
    best = None
    best_score = -1
    for r in range(1, min(ws.max_row, max_scan_row) + 1):
        vals = [_norm_header(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        score = sum(1 for h in hedef if h in vals)
        if score > best_score:
            best_score = score
            best = r
    return best if best_score >= max(3, len(hedef) - 2) else None

def _ref_col_map(ws, header_row):
    cmap = {}
    for c in range(1, ws.max_column + 1):
        val = ws.cell(header_row, c).value
        if val is not None:
            cmap[_norm_header(val)] = c
    return cmap


BULK_TEMPLATE_REQUIRED_FIELDS = (
    "satir_no",
    "tip_adi",
    "parca_no",
    "parca_adi_tr",
    "parca_adi_en",
    "miktar",
)

BULK_TEMPLATE_HEADER_ALIASES = {
    "satir_no": {
        "satir no", "satirno", "sira no", "sira nosu", "sira", "satir",
    },
    "tip_adi": {
        "tip adi", "tipadi", "tip", "tip adi tr",
    },
    "parca_no": {
        "parca no", "parcano", "parca numarasi", "parca num", "parca kodu",
    },
    "parca_adi_tr": {
        "parca adi tr", "parca adi turkce", "parca adi turkce tr", "parca tr",
    },
    "parca_adi_en": {
        "parca adi en", "parca adi ingilizce", "parca adi english", "parca en",
    },
    "miktar": {
        "miktar", "adet", "qty", "quantity",
    },
    "birim": {
        "birim", "b i r i m", "birim adi", "birim adı", "unit",
        "olcu birimi", "olcu_birimi", "ölçü birimi", "measure unit",
    },
}


def _bulk_header_key(value):
    s = header_normalize(value)
    if not s:
        return ""
    s = s.replace("\u0131", "i").replace("\u0130", "i")
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[^a-z0-9]+", " ", s.lower())
    return re.sub(r"\s+", " ", s).strip()


def _bulk_header_field(value):
    key = _bulk_header_key(value)
    if not key:
        return None
    for field, aliases in BULK_TEMPLATE_HEADER_ALIASES.items():
        if key in aliases:
            return field
    return None


def find_bulk_template_header_row(ws, max_scan_row=20):
    best_row = None
    best_score = -1
    for r in range(1, min(ws.max_row, max_scan_row) + 1):
        score = len(map_bulk_template_columns(ws, r))
        if score > best_score:
            best_score = score
            best_row = r
    return best_row if best_score >= 4 else None


def map_bulk_template_columns(ws, header_row):
    col_map = {}
    if not header_row:
        return col_map
    for c in range(1, ws.max_column + 1):
        field = _bulk_header_field(ws.cell(header_row, c).value)
        if field and field not in col_map:
            col_map[field] = c
    return col_map



def group_template_items_by_tip(items, platform, sistem, quantity_mode="bagimli"):
    quantity_mode = "bagimsiz" if str(quantity_mode).strip().lower() == "bagimsiz" else "bagimli"
    templates = {}
    for item in items or []:
        tip = _safe_text(item.get("tip_adi"))
        if not tip:
            continue
        tpl = templates.setdefault(tip, {
            "platform": _safe_text(platform),
            "sistem": _safe_text(sistem),
            "tip": tip,
            "quantity_mode": quantity_mode,
            "items": [],
            "ozet": {
                "parca_sayisi": 0,
                "toplam_fiziksel_satir": 0,
                "son_dogrulama": datetime.now().strftime("%Y-%m-%d %H:%M"),
            },
        })
        tpl["items"].append({
            "satir_no": _safe_text(item.get("satir_no")),
            "tip_adi": tip,
            "parca_no": _safe_text(item.get("parca_no")),
            "parca_tr": _safe_text(item.get("parca_tr")),
            "parca_en": _safe_text(item.get("parca_en")),
            "miktar": max(1, int(item.get("miktar", 1) or 1)),
            "birim": _safe_text(item.get("birim")) or "Adet",
            "excel_satir": int(item.get("excel_satir", 0) or 0),
        })
        tpl["ozet"]["parca_sayisi"] += 1
        tpl["ozet"]["toplam_fiziksel_satir"] += max(1, int(item.get("miktar", 1) or 1))
    return templates


def excel_template_import(file_path, platform, sistem, quantity_mode="bagimli"):
    result = {
        "templates_by_tip": {},
        "warnings": [],
        "errors": [],
        "stats": {
            "total_rows": 0,
            "valid_rows": 0,
            "tip_count": 0,
            "warning_count": 0,
        },
        "header_row": None,
        "column_map": {},
    }
    if not file_path or not os.path.isfile(file_path):
        result["errors"].append("Import dosyasi bulunamadi veya yol bos.")
        return result

    wb = None
    try:
        wb = load_workbook(file_path, data_only=True)
        ws = wb.active
        header_row = find_bulk_template_header_row(ws)
        result["header_row"] = header_row
        if not header_row:
            result["errors"].append("Header satiri bulunamadi.")
            return result

        col_map = map_bulk_template_columns(ws, header_row)
        result["column_map"] = dict(col_map)
        missing_fields = [field for field in BULK_TEMPLATE_REQUIRED_FIELDS if field not in col_map]
        if missing_fields:
            result["errors"].append(
                "Eksik zorunlu kolonlar: " + ", ".join(missing_fields)
            )
            return result

        parsed_items = []
        for excel_row in range(header_row + 1, ws.max_row + 1):
            raw = {}
            for field, col_idx in col_map.items():
                raw[field] = _safe_text(ws.cell(excel_row, col_idx).value)

            if not any(_safe_text(v) for v in raw.values()):
                continue

            result["stats"]["total_rows"] += 1

            tip_adi = _safe_text(raw.get("tip_adi"))
            parca_no = _safe_text(raw.get("parca_no"))
            parca_tr = _safe_text(raw.get("parca_adi_tr"))
            parca_en = _safe_text(raw.get("parca_adi_en"))
            satir_no = _safe_text(raw.get("satir_no")) or str(excel_row)
            miktar_raw = _safe_text(raw.get("miktar"))
            birim = _safe_text(raw.get("birim")) or "Adet"

            if not tip_adi:
                result["warnings"].append(f"Satir {excel_row}: tip adi bos, satir atlandi.")
                continue
            if not parca_no:
                result["warnings"].append(f"Satir {excel_row}: parca no bos, satir atlandi.")
                continue

            if not parca_tr and parca_en:
                parca_tr = parca_en
                result["warnings"].append(
                    f"Satir {excel_row}: parca adi tr bos, parca adi en degeri kullanildi."
                )
            elif not parca_en and parca_tr:
                parca_en = parca_tr
                result["warnings"].append(
                    f"Satir {excel_row}: parca adi en bos, parca adi tr degeri kullanildi."
                )
            elif not parca_tr and not parca_en:
                parca_tr = parca_no
                parca_en = parca_no
                result["warnings"].append(
                    f"Satir {excel_row}: parca adi tr/en bos, parca no varsayilan olarak kullanildi."
                )

            miktar = 1
            if miktar_raw:
                try:
                    miktar_val = float(miktar_raw.replace(",", "."))
                    if miktar_val < 1:
                        raise ValueError
                    miktar = max(1, int(miktar_val))
                    if miktar_val != int(miktar_val):
                        result["warnings"].append(
                            f"Satir {excel_row}: miktar tam sayi degil, asagi yuvarlandi."
                        )
                except Exception:
                    miktar = 1
                    result["warnings"].append(
                        f"Satir {excel_row}: miktar gecersiz, 1 kabul edildi."
                    )

            parsed_items.append({
                "satir_no": satir_no,
                "tip_adi": tip_adi,
                "parca_no": parca_no,
                "parca_tr": parca_tr,
                "parca_en": parca_en,
                "miktar": miktar,
                "birim": birim,  # Excel'den okunan gerçek birim (238. satırda set edildi)
                "excel_satir": excel_row,
            })

        result["templates_by_tip"] = group_template_items_by_tip(
            parsed_items, platform=platform, sistem=sistem, quantity_mode=quantity_mode
        )
        result["stats"]["valid_rows"] = len(parsed_items)
        result["stats"]["tip_count"] = len(result["templates_by_tip"])
        result["stats"]["warning_count"] = len(result["warnings"])

        if result["stats"]["valid_rows"] == 0 and not result["errors"]:
            result["warnings"].append("Import sonucu gecerli satir bulunamadi.")
            result["stats"]["warning_count"] = len(result["warnings"])
        return result
    except Exception as e:
        result["errors"].append(f"Excel import hatasi: {e}")
        return result
    finally:
        if wb is not None:
            wb.close()




def urun_kartlarini_sablondan_guncelle(cfg, template_items, save_cfg=False):
    """Şablondaki parça satırlarını ürün kartlarına işler; birim bilgisini şablondaki değerle günceller."""
    from config_store import urun_ekle_veya_guncelle, cfg_kaydet

    stats = {"created": 0, "updated": 0, "skipped": 0, "unit_updated": 0}
    for item in template_items or []:
        parca_no = _safe_text(item.get("parca_no"))
        ad_tr = _safe_text(item.get("parca_tr") or item.get("ad_tr"))
        ad_en = _safe_text(item.get("parca_en") or item.get("ad_en"))
        birim = _safe_text(item.get("birim")) or "Adet"
        if not parca_no or not ad_tr or not ad_en:
            stats["skipped"] += 1
            continue
        mevcut = None
        for u in cfg.get("urunler", []):
            if _normalize_key(u.get("parca_no", "")) == _normalize_key(parca_no):
                mevcut = u
                break
        eski_birim = _safe_text((mevcut or {}).get("birim")) or "Adet"
        yeni, _urun = urun_ekle_veya_guncelle(
            cfg, parca_no, ad_tr, ad_en,
            nsn=_safe_text(item.get("nsn")),
            uretici_kodu=_safe_text(item.get("manufacturer_code") or item.get("uretici_kodu")),
            birim=birim,
            save_cfg=False,
        )
        if yeni:
            stats["created"] += 1
        else:
            stats["updated"] += 1
            if eski_birim != birim:
                stats["unit_updated"] += 1
    if save_cfg:
        cfg_kaydet(cfg)
    return stats


def _import_template_slug(value):
    value = unicodedata.normalize("NFKD", _safe_text(value))
    value = "".join(ch for ch in value if not unicodedata.combining(ch))
    value = re.sub(r"[^A-Za-z0-9]+", "_", value).strip("_").lower()
    return value or "template"


def _build_imported_template_ozet(items):
    items = list(items or [])
    return {
        "parca_sayisi": len(items),
        "toplam_fiziksel_satir": sum(max(1, int(item.get("miktar", 1) or 1)) for item in items),
        "uyari_sayisi": 0,
        "hata_sayisi": 0,
        "son_dogrulama": datetime.now().strftime("%Y-%m-%d %H:%M"),
    }


def _imported_templates_dir():
    yol = os.path.join(uygulama_klasoru(), "imported_templates")
    os.makedirs(yol, exist_ok=True)
    return yol


def _imported_template_file_name(platform, sistem, tip):
    temel = "__".join([
        _import_template_slug(platform),
        _import_template_slug(sistem),
        _import_template_slug(tip),
    ])
    kimlik = "|".join([
        _tr_norm(_safe_text(platform)),
        _tr_norm(_safe_text(sistem)),
        _tr_norm(_safe_text(tip)),
    ])
    ozet = hashlib.sha1(kimlik.encode("utf-8")).hexdigest()[:8]
    return f"{temel}__{ozet}.xlsx"


def _imported_template_temp_path(final_path):
    kok, ext = os.path.splitext(final_path)
    token = datetime.now().strftime("%Y%m%d%H%M%S%f")
    return f"{kok}.tmp_{token}{ext}"


def _restore_imported_template_file(target_path, backup_path, existed_before):
    if backup_path and os.path.exists(backup_path):
        os.replace(backup_path, target_path)
    elif not existed_before and os.path.exists(target_path):
        os.remove(target_path)


def _write_imported_template_workbook(template_data, target_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Template"
    ws.append([
        "SATIR NO",
        "TIP ADI",
        "PARCA NO",
        "PARCA ADI(TR)",
        "PARCA ADI (EN)",
        "MIKTAR",
        "BIRIM",
    ])
    for item in template_data.get("items", []):
        ws.append([
            _safe_text(item.get("satir_no")),
            _safe_text(template_data.get("tip") or item.get("tip_adi")),
            _safe_text(item.get("parca_no")),
            _safe_text(item.get("parca_tr")),
            _safe_text(item.get("parca_en")),
            max(1, int(item.get("miktar", 1) or 1)),
            _safe_text(item.get("birim")) or "Adet",
        ])
    os.makedirs(os.path.dirname(target_path), exist_ok=True)
    wb.save(target_path)
    wb.close()
    return target_path


def save_imported_templates(import_result, source_file_path=None):
    templates_by_tip = (import_result or {}).get("templates_by_tip") or {}
    result = {
        "saved": [],
        "warnings": [],
        "errors": [],
        "stats": {
            "template_count": 0,
            "created_count": 0,
            "updated_count": 0,
            "failed_count": 0,
            "preview_warning_count": len((import_result or {}).get("warnings") or []),
        },
    }
    if not templates_by_tip:
        result["errors"].append("Kaydedilecek template bulunamadi.")
        return result

    cfg = cfg_oku()
    storage_dir = _imported_templates_dir()
    staged_ops = []

    for tip_key, template_data in sorted(templates_by_tip.items(), key=lambda x: _tr_norm(str(x[0]))):
        template_data = template_data or {}
        platform = _safe_text(template_data.get("platform"))
        sistem = _safe_text(template_data.get("sistem"))
        tip = _safe_text(template_data.get("tip") or tip_key)
        items = list(template_data.get("items") or [])
        quantity_mode = "bagimsiz" if str(
            template_data.get("quantity_mode", "bagimli")
        ).strip().lower() == "bagimsiz" else "bagimli"

        if not platform or not sistem or not tip:
            result["errors"].append(
                f"Template kaydi atlandi: platform/sistem/tip eksik ({platform}/{sistem}/{tip})."
            )
            continue
        if not items:
            result["warnings"].append(f"{platform}/{sistem}/{tip}: kaydedilecek item yok, atlandi.")
            continue

        target_path = os.path.join(storage_dir, _imported_template_file_name(platform, sistem, tip))
        temp_path = _imported_template_temp_path(target_path)

        try:
            _write_imported_template_workbook({
                **template_data,
                "tip": tip,
                "items": items,
            }, temp_path)
            staged_ops.append({
                "platform": platform,
                "sistem": sistem,
                "tip": tip,
                "dosya_yolu": target_path,
                "quantity_mode": quantity_mode,
                "item_count": len(items),
                "temp_path": temp_path,
                "ozet": template_data.get("ozet") or _build_imported_template_ozet(items),
                "existed_before": os.path.isfile(target_path),
            })
        except Exception as e:
            if os.path.exists(temp_path):
                try:
                    os.remove(temp_path)
                except Exception:
                    pass
            result["errors"].append(f"{platform}/{sistem}/{tip}: kayit hatasi: {e}")
            result["stats"]["failed_count"] += 1

    executed_ops = []
    for op in staged_ops:
        backup_path = None
        try:
            if op["existed_before"] and os.path.isfile(op["dosya_yolu"]):
                backup_path = op["dosya_yolu"] + ".bak_" + datetime.now().strftime("%Y%m%d%H%M%S%f")
                shutil.copy2(op["dosya_yolu"], backup_path)
            os.replace(op["temp_path"], op["dosya_yolu"])
            eklendi, guncellendi, kayit_id = sablon_ekle_veya_guncelle(
                cfg,
                op["platform"],
                op["sistem"],
                op["tip"],
                op["dosya_yolu"],
                ozet=op["ozet"],
                miktar_modu=op["quantity_mode"],
                save_cfg=False,
                extra_fields={
                    "kaynak_turu": "bulk_import",
                    "kaynak_dosya": source_file_path or "",
                },
            )
            op["backup_path"] = backup_path
            op["kayit_id"] = kayit_id
            op["created"] = bool(eklendi)
            op["updated"] = bool(guncellendi)
            executed_ops.append(op)
        except Exception as e:
            if os.path.exists(op["temp_path"]):
                try:
                    os.remove(op["temp_path"])
                except Exception:
                    pass
            try:
                _restore_imported_template_file(op["dosya_yolu"], backup_path, op["existed_before"])
            except Exception:
                pass
            if backup_path and os.path.exists(backup_path):
                try:
                    os.remove(backup_path)
                except Exception:
                    pass
            result["errors"].append(f"{op['platform']}/{op['sistem']}/{op['tip']}: kayit hatasi: {e}")
            result["stats"]["failed_count"] += 1

    try:
        if executed_ops:
            cfg_kaydet(cfg)
            for op in executed_ops:
                if op.get("created"):
                    result["stats"]["created_count"] += 1
                if op.get("updated"):
                    result["stats"]["updated_count"] += 1
                result["saved"].append({
                    "id": op.get("kayit_id"),
                    "platform": op["platform"],
                    "sistem": op["sistem"],
                    "tip": op["tip"],
                    "dosya_yolu": op["dosya_yolu"],
                    "quantity_mode": op["quantity_mode"],
                    "item_count": op["item_count"],
                    "created": op.get("created", False),
                    "updated": op.get("updated", False),
                })
            for op in executed_ops:
                backup_path = op.get("backup_path")
                if backup_path and os.path.exists(backup_path):
                    try:
                        os.remove(backup_path)
                    except Exception:
                        pass
        result["stats"]["template_count"] = len(result["saved"])
        return result
    except Exception as e:
        for op in reversed(executed_ops):
            try:
                _restore_imported_template_file(
                    op["dosya_yolu"], op.get("backup_path"), op.get("existed_before", False)
                )
            except Exception:
                pass
            backup_path = op.get("backup_path")
            if backup_path and os.path.exists(backup_path):
                try:
                    os.remove(backup_path)
                except Exception:
                    pass
        result["errors"].append(f"Config kaydedilemedi, degisiklikler geri alindi: {e}")
        result["saved"] = []
        result["stats"]["template_count"] = 0
        result["stats"]["created_count"] = 0
        result["stats"]["updated_count"] = 0
        result["stats"]["failed_count"] = max(result["stats"]["failed_count"], len(staged_ops))
        return result


def build_bulk_import_test_summary(import_result, save_result=None):
    import_result = import_result or {}
    save_result = save_result or {}

    tipler = import_result.get("templates_by_tip") or {}
    import_stats = import_result.get("stats") or {}
    import_errors = list(import_result.get("errors") or [])
    import_warnings = list(import_result.get("warnings") or [])
    tip_adlari = sorted(tipler.keys())

    lines = []
    lines.append(
        f"Preview: {import_stats.get('tip_count', len(tipler))} tip, "
        f"{import_stats.get('valid_rows', 0)} gecerli satir, "
        f"{len(import_warnings)} warning, {len(import_errors)} hata"
    )
    if tip_adlari:
        lines.append(
            "Preview tipler: " + ", ".join(tip_adlari[:8]) +
            ("..." if len(tip_adlari) > 8 else "")
        )

    if save_result:
        save_stats = save_result.get("stats") or {}
        saved = list(save_result.get("saved") or [])
        saved_tips = [x.get("tip", "") for x in saved if x.get("tip")]
        lines.append(
            f"Save: {save_stats.get('template_count', len(saved))} kayit, "
            f"{save_stats.get('created_count', 0)} yeni, "
            f"{save_stats.get('updated_count', 0)} guncellendi, "
            f"{save_stats.get('failed_count', 0)} basarisiz"
        )
        if saved_tips:
            lines.append(
                "Kaydedilen tipler: " + ", ".join(saved_tips[:8]) +
                ("..." if len(saved_tips) > 8 else "")
            )
        save_errors = list(save_result.get("errors") or [])
        save_warnings = list(save_result.get("warnings") or [])
        lines.append(
            f"Save mesajlari: {len(save_warnings)} warning, {len(save_errors)} hata"
        )

    return "\n".join(lines)


def referans_sablon_oku(dosya_yolu):
    sonuc = {
        "gecerli": True,
        "hatalar": [],
        "uyarilar": [],
        "eksik_basliklar": [],
        "parca_sayisi": 0,
        "toplam_fiziksel_satir": 0,
        "ilk_parcalar": [],
        "parcalar": [],
        "ozet": {},
    }
    if not dosya_yolu or not os.path.isfile(dosya_yolu):
        sonuc["gecerli"] = False
        sonuc["hatalar"].append("Dosya bulunamadı veya yol boş.")
        return sonuc
    try:
        wb = load_workbook(dosya_yolu, data_only=True)
        ws = wb.active
        header_row = _find_header_row(ws, REFERANS_ZORUNLU_BASLIKLAR)
        if not header_row:
            sonuc["gecerli"] = False
            sonuc["hatalar"].append("Referans şablonda başlık satırı bulunamadı.")
            wb.close()
            return sonuc

        cmap = _ref_col_map(ws, header_row)
        eksik = [h for h in REFERANS_ZORUNLU_BASLIKLAR if _norm_header(h) not in cmap]
        sonuc["eksik_basliklar"] = eksik
        if eksik:
            sonuc["gecerli"] = False
            sonuc["hatalar"].append("Eksik başlıklar: " + ", ".join(eksik))
            wb.close()
            return sonuc

        # Opsiyonel başlıklar — yoksa uyarı ver ama şablonu geçersiz sayma
        for h in REFERANS_OPSIYONEL_BASLIKLAR:
            if _norm_header(h) not in cmap:
                sonuc["uyarilar"].append(f"'{h}' kolonu bulunamadı — varsayılan değer kullanılacak (Adet)")

        def getv(row_idx, header_name):
            col = cmap.get(_norm_header(header_name))
            return _safe_text(ws.cell(row_idx, col).value) if col else ""

        bos_ardisik = 0
        for r in range(header_row + 1, ws.max_row + 1):
            part_no = getv(r, "PARÇA NO")
            tr = getv(r, "PARÇA ADI(TR)")
            en = getv(r, "PARÇA ADI (EN)")
            tip = getv(r, "TİP ADI")
            miktar_raw = getv(r, "MİKTAR")
            birim = getv(r, "BİRİM") or "Adet"
            satir_no = getv(r, "SATIR NO")

            if not any([part_no, tr, en, tip, miktar_raw]):
                bos_ardisik += 1
                if bos_ardisik >= 5:
                    break
                continue
            bos_ardisik = 0

            if not part_no:
                sonuc["uyarilar"].append(f"Satır {r}: Parça No boş.")
                continue

            try:
                miktar = int(float(str(miktar_raw).replace(",", "."))) if miktar_raw else 1
            except Exception:
                miktar = 1
                sonuc["uyarilar"].append(f"Satır {r}: Miktar sayıya çevrilemedi, 1 kabul edildi.")
            miktar = max(1, miktar)

            parca = {
                "excel_satir": r,
                "satir_no": satir_no or str(len(sonuc["parcalar"]) + 1),
                "tip_adi": tip,
                "parca_no": part_no,
                "parca_tr": tr,
                "parca_en": en,
                "miktar": miktar,
                "birim": birim,
            }
            sonuc["parcalar"].append(parca)

        wb.close()

        tekrar = {}
        for p in sonuc["parcalar"]:
            tekrar[p["parca_no"]] = tekrar.get(p["parca_no"], 0) + 1
        tekrarlar = [k for k, v in tekrar.items() if v > 1]
        if tekrarlar:
            sonuc["uyarilar"].append(
                f"{len(tekrarlar)} parça no birden fazla kez kullanılmış: " +
                ", ".join(tekrarlar[:5]) + ("..." if len(tekrarlar) > 5 else "")
            )

        sonuc["parca_sayisi"] = len(sonuc["parcalar"])
        sonuc["toplam_fiziksel_satir"] = sum(p["miktar"] for p in sonuc["parcalar"])
        sonuc["ilk_parcalar"] = [
            {
                "satir": p["excel_satir"],
                "no": p["parca_no"],
                "en": p["parca_en"],
                "tr": p["parca_tr"],
                "miktar": p["miktar"],
                "birim": p["birim"],
            }
            for p in sonuc["parcalar"][:20]
        ]
        if sonuc["parca_sayisi"] == 0:
            sonuc["gecerli"] = False
            sonuc["hatalar"].append("Şablonda okunabilir parça satırı bulunamadı.")

        sonuc["ozet"] = {
            "parca_sayisi": sonuc["parca_sayisi"],
            "toplam_fiziksel_satir": sonuc["toplam_fiziksel_satir"],
            "uyari_sayisi": len(sonuc["uyarilar"]),
            "hata_sayisi": len(sonuc["hatalar"]),
            "son_dogrulama": datetime.now().strftime("%Y-%m-%d %H:%M"),
        }
        return sonuc
    except Exception as e:
        sonuc["gecerli"] = False
        sonuc["hatalar"].append(f"Şablon okuma hatası: {e}")
        return sonuc


def sablon_dogrula_detayli(dosya_yolu):
    return referans_sablon_oku(dosya_yolu)

def sablon_dogrula(dosya_yolu):
    sonuc = sablon_dogrula_detayli(dosya_yolu)
    if not sonuc["gecerli"]:
        return False, " | ".join(sonuc["hatalar"])
    return True, ""

def sablon_cakisma_kontrol(cfg, platform, sistem, tip, yeni_parca_sayisi):
    mevcut = sablon_bul(cfg, platform, sistem, tip)
    if not mevcut:
        return None
    ozet = mevcut.get("ozet", {})
    eski_sayisi = ozet.get("parca_sayisi", 0)
    eski_satir = ozet.get("toplam_fiziksel_satir", eski_sayisi)
    fark = yeni_parca_sayisi - eski_sayisi
    mesaj = (
        f"Mevcut kayıtta {eski_sayisi} referans parça / {eski_satir} toplam fiziksel satır vardı. "
        f"Yeni şablonda {yeni_parca_sayisi} referans parça bulundu."
    )
    if fark > 0:
        mesaj += f" {fark} yeni referans parça eklenmiş."
    elif fark < 0:
        mesaj += f" {abs(fark)} referans parça eksilmiş."
    else:
        mesaj += " Parça sayısı aynı."
    return {
        "var": True,
        "eski_sayisi": eski_sayisi,
        "yeni_sayisi": yeni_parca_sayisi,
        "fark": fark,
        "mesaj": mesaj,
    }

def sablon_ekle_veya_guncelle(cfg, platform, sistem, tip, dosya_yolu, ozet=None,
                              miktar_modu="bagimli", save_cfg=True, extra_fields=None):
    p, s, t = platform.strip(), sistem.strip(), tip.strip()
    miktar_modu = "bagimsiz" if str(miktar_modu).strip().lower() == "bagimsiz" else "bagimli"
    extra_fields = dict(extra_fields or {})
    for kayit in cfg.setdefault("sablonlar", []):
        if (_tr_norm(kayit.get("platform", "")) == _tr_norm(p) and
                _tr_norm(kayit.get("sistem",   "")) == _tr_norm(s) and
                _tr_norm(kayit.get("tip",      "")) == _tr_norm(t)):
            kayit["dosya_yolu"] = dosya_yolu
            kayit["aktif"] = True
            kayit["miktar_modu"] = miktar_modu
            if ozet:
                kayit["ozet"] = ozet
            for k, v in extra_fields.items():
                if v not in (None, ""):
                    kayit[k] = v
            if save_cfg:
                cfg_kaydet(cfg)
            return False, True, kayit["id"]
    yeni_id = sablon_id_uret()
    yeni_kayit = {
        "id": yeni_id, "platform": p, "sistem": s, "tip": t,
        "dosya_yolu": dosya_yolu, "aktif": True, "miktar_modu": miktar_modu,
    }
    if ozet:
        yeni_kayit["ozet"] = ozet
    for k, v in extra_fields.items():
        if v not in (None, ""):
            yeni_kayit[k] = v
    cfg.setdefault("sablonlar", []).append(yeni_kayit)
    if save_cfg:
        cfg_kaydet(cfg)
    return True, False, yeni_id

def sablon_sil(cfg, sablon_id):
    onceki = len(cfg.get("sablonlar", []))
    cfg["sablonlar"] = [x for x in cfg.get("sablonlar", []) if x.get("id") != sablon_id]
    if len(cfg["sablonlar"]) < onceki:
        cfg_kaydet(cfg)
        return True
    return False

def sablon_snapshot(sablon_yolu):
    # Geri uyumluluk için isim korunuyor; artık referans şablon parse ediliyor.
    return referans_sablon_oku(sablon_yolu)


