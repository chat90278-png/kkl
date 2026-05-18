"""
preview_services.py — KKL önizleme servisleri

Değişiklikler (minimal):
  - build_queue_preview() artık per-queue direct/substitute/bos_seri/extra_physical
    istatistiklerini döner.
  - preview_summary_lines() bu ayrıntılı istatistikleri de gösterir.
  - Dış API değişmedi.
"""

from __future__ import annotations

from typing import Any, Dict, List, Tuple

from ktd_services import kuyruk_filtrele
from output_services import veri_hazirla, uretim_istatistikleri
from core_utils import _safe_text


def build_queue_preview(
    template_parts: List[dict],
    parcalar,
    ktd_col_map:    dict,
    seri_col:       int,
    rev_col:        int,
    cfg:            dict | None = None,
    miktar_modu:    str = "bagimli",
) -> Dict[str, Any]:
    """
    Tek bir kuyruk için preview verisini üretir.

    İstatistikler artık direct / substitute / bos_seri / extra_physical ayrımını içerir.
    """
    rows  = veri_hazirla(
        template_parts=template_parts or [],
        parcalar=parcalar,
        ktd_col_map=ktd_col_map or {},
        seri_col=seri_col,
        rev_col=rev_col,
        cfg=cfg or {},
        miktar_modu=miktar_modu,
    )
    stats = uretim_istatistikleri(rows)
    return {
        "rows":      rows,
        "stats":     stats,
        "row_count": len(rows),
    }


def build_sheet_preview(
    sheet_name:  str,
    sistem_data: dict,
    cfg:         dict | None = None,
) -> Dict[str, Any]:
    """
    Bir sheet altındaki tüm kuyruklar için preview üretir.

    Beklenen sistem_data yapısı:
    {
        "kuyruklar":       [...],
        "parcalar":        pandas.DataFrame,
        "ktd_col_map":     {...},
        "ref_template":    {...},
        "miktar_modu":     "bagimli" | "bagimsiz",
        "nihai_platform":  "...",
        "nihai_sistem":    "...",
        "nihai_tip":       "..."
    }
    """
    sistem_data  = sistem_data or {}
    kuyruklar    = list(sistem_data.get("kuyruklar") or [])
    parcalar     = sistem_data.get("parcalar")
    ktd_col_map  = sistem_data.get("ktd_col_map") or {}
    ref_template = sistem_data.get("ref_template") or {}
    miktar_modu  = _safe_text(sistem_data.get("miktar_modu") or "bagimli").lower()
    if miktar_modu != "bagimsiz":
        miktar_modu = "bagimli"

    template_parts  = list(ref_template.get("parcalar") or [])
    queue_previews: List[Dict[str, Any]] = []
    combined_rows:  List[dict]           = []

    for kuyruk in kuyruklar:
        queue_name = _safe_text((kuyruk or {}).get("ad"))
        seri_col   = int((kuyruk or {}).get("seri_col", 0) or 0)
        rev_col    = int((kuyruk or {}).get("rev_col",  0) or 0)

        kuyruk_parcalari = kuyruk_filtrele(parcalar, seri_col)
        preview = build_queue_preview(
            template_parts=template_parts,
            parcalar=kuyruk_parcalari,
            ktd_col_map=ktd_col_map,
            seri_col=seri_col,
            rev_col=rev_col,
            cfg=cfg or {},
            miktar_modu=miktar_modu,
        )

        queue_result = {
            "sheet_name": sheet_name,
            "queue_name": queue_name,
            "seri_col":   seri_col,
            "rev_col":    rev_col,
            "rows":       preview["rows"],
            "stats":      preview["stats"],
            "row_count":  preview["row_count"],
        }
        queue_previews.append(queue_result)

        for row in preview["rows"]:
            row_copy                     = dict(row)
            row_copy["__sheet_name"]     = sheet_name
            row_copy["__queue_name"]     = queue_name
            combined_rows.append(row_copy)

    return {
        "sheet_name":    sheet_name,
        "platform":      _safe_text(sistem_data.get("nihai_platform")),
        "sistem":        _safe_text(sistem_data.get("nihai_sistem")),
        "tip":           _safe_text(sistem_data.get("nihai_tip")),
        "miktar_modu":   miktar_modu,
        "queue_previews": queue_previews,
        "rows":          combined_rows,
        "stats":         uretim_istatistikleri(combined_rows),
        "queue_count":   len(queue_previews),
        "row_count":     len(combined_rows),
    }


def build_multi_sheet_preview(
    sistem_verileri:      Dict[str, dict],
    selected_sheet_names: List[str] | None = None,
    cfg:                  dict | None = None,
) -> Dict[str, Any]:
    """
    Birden çok seçili sheet için birleşik preview üretir.
    """
    sistem_verileri = sistem_verileri or {}
    if selected_sheet_names:
        hedef_sheetler = [x for x in selected_sheet_names if x in sistem_verileri]
    else:
        hedef_sheetler = list(sistem_verileri.keys())

    sheet_results: List[Dict[str, Any]] = []
    all_rows:      List[dict]           = []
    toplam_kuyruk: int                  = 0

    for sheet_name in hedef_sheetler:
        sonuc = build_sheet_preview(
            sheet_name,
            sistem_verileri.get(sheet_name) or {},
            cfg=cfg or {},
        )
        sheet_results.append(sonuc)
        toplam_kuyruk += sonuc.get("queue_count", 0)
        all_rows.extend(sonuc.get("rows") or [])

    genel_stats = uretim_istatistikleri(all_rows)

    return {
        "sheet_results": sheet_results,
        "rows":          all_rows,
        "stats":         genel_stats,
        "sheet_count":   len(sheet_results),
        "queue_count":   toplam_kuyruk,
        "row_count":     len(all_rows),
    }


def preview_summary_lines(preview_result: Dict[str, Any]) -> List[str]:
    """
    GUI'de kısa özet göstermek için okunabilir satırlar üretir.
    Artık direct / substitute / bos_seri / extra_physical ayrımını da içerir.
    """
    preview_result = preview_result or {}
    stats          = preview_result.get("stats") or {}

    lines = [
        f"Sheet sayısı    : {preview_result.get('sheet_count', 0)}",
        f"Kuyruk sayısı   : {preview_result.get('queue_count', 0)}",
        f"Toplam satır    : {preview_result.get('row_count', 0)}",
        f"Seri dolu       : {stats.get('seri_dolu', 0)}",
        f"Revizyon dolu   : {stats.get('rev_dolu', 0)}",
        f"Ünite yapısal altı: {stats.get('unite_alti', 0)}",
        "───────────────────────────────",
        f"  Doğrudan (direct)     : {stats.get('direct', 0)}",
        f"  İkame (substitute)    : {stats.get('substitute', 0)}",
        f"  Seri boş (bos)        : {stats.get('bos_seri', 0)}",
        f"  Şablonda yok (extra)  : {stats.get('extra_physical', 0)}",
        f"  Toplam eşleşmeyen     : {stats.get('eslesmeyen', 0)}",
    ]
    return lines


def preview_per_queue_summary(sheet_preview: Dict[str, Any]) -> List[Dict[str, Any]]:
    """
    Bir sheet'in her kuyruğu için ayrı istatistik satırı döner.
    GUI'de kuyruk bazlı tablo gösterimi için kullanılabilir.

    Örnek dönüş:
    [
        {
            "queue_name": "KYR-001",
            "row_count": 12,
            "direct": 9,
            "substitute": 2,
            "bos_seri": 1,
            "extra_physical": 0,
            "eslesmeyen": 1,
        },
        ...
    ]
    """
    rows_out: List[Dict[str, Any]] = []
    for qp in sheet_preview.get("queue_previews") or []:
        stats = qp.get("stats") or {}
        rows_out.append({
            "queue_name":     qp.get("queue_name", ""),
            "row_count":      qp.get("row_count",  0),
            "direct":         stats.get("direct",         0),
            "substitute":     stats.get("substitute",     0),
            "bos_seri":       stats.get("bos_seri",       0),
            "extra_physical": stats.get("extra_physical", 0),
            "eslesmeyen":     stats.get("eslesmeyen",     0),
            "seri_dolu":      stats.get("seri_dolu",      0),
        })
    return rows_out


def build_preview_table_rows(preview_result: Dict[str, Any]) -> List[Tuple[Any, ...]]:
    """
    Treeview/tablo için düz tuple listesi döndürür.
    """
    rows = []
    for item in preview_result.get("rows") or []:
        rows.append(
            (
                item.get("__sheet_name",  ""),
                item.get("__queue_name",  ""),
                item.get("No_",           ""),
                item.get("Parça No",      ""),
                item.get("Parça Adı-TR",  ""),
                item.get("Parça Adı-EN",  ""),
                item.get("Fiziki Seri No",""),
                item.get("Fiziki Revizyon", ""),
                item.get("NSN",           ""),
                item.get("Üretici Kodu",  ""),
                item.get("Konfigürasyon Onayına Engel Durumu", ""),
                item.get("Eşleşme Tipi",  ""),
            )
        )
    return rows
