
from __future__ import annotations

import os
from typing import Any, Callable, Dict, List, Tuple

from core_utils import _safe_text
from output_services import veri_hazirla, uretim_istatistikleri, kkl_olustur


ProgressCallback = Callable[[str, Dict[str, Any]], None]


def build_conversion_tasks(
    secili_kuyruklar: List[Tuple[str, dict]],
    sistem_verileri: Dict[str, dict],
    cikti_klasoru: str,
    default_tip: str = "",
) -> List[dict]:
    """
    GUI tarafında seçilmiş kuyruklardan üretim görev listesi oluşturur.

    secili_kuyruklar:
        [(sheet_name, kuyruk_dict), ...]

    sistem_verileri[sheet_name]:
        {
            "nihai_platform": ...,
            "nihai_sistem": ...,
            "nihai_tip": ...,
            "ref_template": ...,
            "parcalar": ...,
            "ktd_col_map": ...,
            "miktar_modu": ...
        }
    """
    tasks: List[dict] = []

    for sheet_name, kq in secili_kuyruklar or []:
        veri_sis = (sistem_verileri or {}).get(sheet_name) or {}
        tasks.append(
            {
                "sheet_name": sheet_name,
                "kq": dict(kq or {}),
                "nihai_plat": _safe_text(veri_sis.get("nihai_platform")),
                "nihai_sis": _safe_text(veri_sis.get("nihai_sistem")),
                "nihai_tip": _safe_text(veri_sis.get("nihai_tip")) or _safe_text(default_tip),
                "ref_template": veri_sis.get("ref_template"),
                "parcalar": veri_sis.get("parcalar"),
                "ktd_col_map": veri_sis.get("ktd_col_map") or {},
                "miktar_modu": _safe_text(veri_sis.get("miktar_modu") or "bagimli"),
                "cikti_klasoru": cikti_klasoru,
            }
        )

    return tasks


def build_output_file_name(nihai_plat: str, nihai_sis: str, kuyruk_adi: str) -> str:
    dosya = f"{_safe_text(nihai_plat)}_{_safe_text(nihai_sis)}_{_safe_text(kuyruk_adi)}.xlsx"
    return dosya.replace("/", "-").replace("\\", "-")


def build_output_title(nihai_plat: str, kuyruk_adi: str, nihai_sis: str, nihai_tip: str) -> str:
    return (
        f"{_safe_text(nihai_plat)} "
        f"{_safe_text(kuyruk_adi)} "
        f"{_safe_text(nihai_sis)} "
        f"{_safe_text(nihai_tip)} Tipi Konfigürasyon Listesi"
    ).strip()


def build_output_ust_baslik(nihai_plat: str, nihai_sis: str, nihai_tip: str) -> str:
    """
    Üst başlık metni — kuyruk adı olmadan, büyük harfli.
    Örnek: 'AKINCI GUC TIP-ALFA KONFİGÜRASYON KONTROL LİSTESİ'
    """
    parcalar = [_safe_text(nihai_plat), _safe_text(nihai_sis), _safe_text(nihai_tip)]
    on_kisim = " ".join(p for p in parcalar if p)
    return (f"{on_kisim} KONFİGÜRASYON KONTROL LİSTESİ").strip().upper()


def run_conversion_task(task: dict, cfg: dict | None = None) -> Dict[str, Any]:
    """
    Tek bir üretim görevini çalıştırır ve dosyayı oluşturur.
    """
    task = task or {}

    nihai_plat = _safe_text(task.get("nihai_plat"))
    nihai_sis = _safe_text(task.get("nihai_sis"))
    nihai_tip = _safe_text(task.get("nihai_tip"))
    ref_template = task.get("ref_template") or {}
    kq = task.get("kq") or {}
    kuyruk_adi = _safe_text(kq.get("ad"))
    seri_col = int(kq.get("seri_col", 0) or 0)
    rev_col = int(kq.get("rev_col", 0) or 0)
    cikti_klasoru = _safe_text(task.get("cikti_klasoru"))
    miktar_modu = _safe_text(task.get("miktar_modu") or "bagimli")
    if miktar_modu != "bagimsiz":
        miktar_modu = "bagimli"

    if not ref_template:
        raise ValueError(
            f"Referans şablon bulunamadı: {nihai_plat} / {nihai_sis} / {nihai_tip}"
        )

    template_parts = list(ref_template.get("parcalar") or [])
    veri = veri_hazirla(
        template_parts=template_parts,
        parcalar=task.get("parcalar"),
        ktd_col_map=task.get("ktd_col_map") or {},
        seri_col=seri_col,
        rev_col=rev_col,
        cfg=cfg or {},
        miktar_modu=miktar_modu,
    )

    dosya = build_output_file_name(nihai_plat, nihai_sis, kuyruk_adi)
    cikti_tam = os.path.join(cikti_klasoru, dosya)
    baslik = build_output_title(nihai_plat, kuyruk_adi, nihai_sis, nihai_tip)
    ust_baslik = build_output_ust_baslik(nihai_plat, nihai_sis, nihai_tip)
    sayi = kkl_olustur(cikti_tam, baslik, kuyruk_adi, veri, ust_baslik=ust_baslik)
    ist = uretim_istatistikleri(veri)

    return {
        "success": True,
        "sheet_name": task.get("sheet_name"),
        "queue_name": kuyruk_adi,
        "file_name": dosya,
        "output_path": cikti_tam,
        "title": baslik,
        "row_count": sayi,
        "stats": ist,
        "rows": veri,
    }


def run_conversion_tasks(
    tasks: List[dict],
    cfg: dict | None = None,
    progress_callback: ProgressCallback | None = None,
) -> Dict[str, Any]:
    """
    Çoklu üretim görevlerini sırayla çalıştırır.

    progress_callback(event, payload) event tipleri:
        - "durum"
        - "log"
        - "progress"
    """
    tasks = list(tasks or [])
    results: List[dict] = []
    errors: List[dict] = []
    basari = 0
    toplam = len(tasks)

    for i, task in enumerate(tasks, start=1):
        kq = task.get("kq") or {}
        dosya = build_output_file_name(
            task.get("nihai_plat", ""),
            task.get("nihai_sis", ""),
            kq.get("ad", ""),
        )

        if progress_callback:
            progress_callback("durum", {"message": f"Oluşturuluyor: {dosya}", "index": i, "total": toplam})

        try:
            result = run_conversion_task(task, cfg=cfg or {})
            basari += 1
            results.append(result)

            if progress_callback:
                progress_callback(
                    "log",
                    {
                        "level": "ok",
                        "message": f"✔  {result['file_name']}  ({result['row_count']} fiziksel satır)",
                        "result": result,
                    },
                )
                progress_callback(
                    "log",
                    {
                        "level": "info",
                        "message": (
                            f"    Seri dolu: {result['stats']['seri_dolu']}/{result['stats']['toplam']}  |  "
                            f"Rev dolu: {result['stats']['rev_dolu']}/{result['stats']['toplam']}  |  "
                            f"Ünite Yapısal Altı: {result['stats']['unite_alti']}  |  "
                            f"Eşleşme zayıf/boş: {result['stats']['eslesmeyen']}"
                        ),
                        "result": result,
                    },
                )
        except Exception as e:
            err = {
                "success": False,
                "sheet_name": task.get("sheet_name"),
                "queue_name": _safe_text(kq.get("ad")),
                "file_name": dosya,
                "error": str(e),
            }
            errors.append(err)
            if progress_callback:
                progress_callback(
                    "log",
                    {
                        "level": "err",
                        "message": f"✘  {dosya}  →  {e}",
                        "error": err,
                    },
                )

        if progress_callback:
            progress_callback("progress", {"value": i, "total": toplam})

    summary = {
        "success": basari == toplam and toplam > 0,
        "results": results,
        "errors": errors,
        "basari": basari,
        "toplam": toplam,
    }
    return summary


def summarize_conversion_result(summary: Dict[str, Any]) -> List[str]:
    """
    GUI veya log ekranında göstermek için kısa özet satırları döndürür.
    """
    summary = summary or {}
    lines = [f"Tamamlandı: {summary.get('basari', 0)}/{summary.get('toplam', 0)} dosya."]

    for result in summary.get("results") or []:
        lines.append(
            f"{result.get('file_name','')}: "
            f"{result.get('row_count', 0)} satır, "
            f"seri {result.get('stats', {}).get('seri_dolu', 0)}/{result.get('stats', {}).get('toplam', 0)}"
        )

    for err in summary.get("errors") or []:
        lines.append(f"Hata - {err.get('file_name','')}: {err.get('error','')}")

    return lines
