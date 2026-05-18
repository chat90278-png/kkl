import re
import unicodedata
import pandas as pd
from openpyxl import load_workbook

from core_utils import _safe_text, _normalize_key

# ── REV/YP token kümeleri (genişletilmiş) ─────────────────────────
_KTD_REV_TOKENS = frozenset({
    "rev", "revizyon", "revızyon", "revision", "rev.", "revizyon no",
})
_KTD_YP_TOKENS = frozenset({
    "yp", "y/p", "y p", "yapisal", "yapsal", "yapısal",
    "yapisal alti", "yapsal alti",
})

def ktd_sistemler(yol):
    return pd.ExcelFile(yol).sheet_names


def ktd_c3_oku(yol, sheet_name):
    """[YENİ v4] Verilen sheet'in C3 hücresini okur, temizlenmiş string döner."""
    try:
        wb = load_workbook(yol, read_only=True, data_only=True)
        ws = wb[sheet_name]
        val = ws["C3"].value
        wb.close()
        if val:
            # Normalize: büyük harf, çoklu boşluk → tek, strip
            s = str(val).upper().strip()
            s = re.sub(r"\s+", " ", s)
            return s
    except Exception:
        pass
    return ""


def ktd_sistem_oku(yol, sistem, kuyruk_row=6, baslik_row=7, data_start_row=8, tip_row=4):
    """
    KTD sheet'ini okur. Satır parametreleri 1-bazlı Excel satır numaralarıdır.
    - kuyruk_row: gerçek kuyruk adlarının olduğu satır
    - baslik_row: REV/YP/sabit kolon başlıklarının olduğu satır
    - data_start_row: ilk ürün/veri satırı
    - tip_row: KTD tip satırı
    """
    df = pd.read_excel(yol, sheet_name=sistem, header=None, dtype=str)

    kuyruk_idx = max(0, int(kuyruk_row or 6) - 1)
    baslik_idx = max(0, int(baslik_row or 7) - 1)
    data_idx = max(0, int(data_start_row or 8) - 1)
    tip_idx = max(0, int(tip_row or 4) - 1)

    if len(df.index) == 0:
        raise ValueError(f"'{sistem}' sheet'i boş.")

    baslik_satiri = df.iloc[baslik_idx] if len(df.index) > baslik_idx else df.iloc[min(len(df.index)-1, 6)]
    kuyruk_satiri = df.iloc[kuyruk_idx] if len(df.index) > kuyruk_idx else df.iloc[min(len(df.index)-1, 5)]
    # Yardımcı kolon tespiti özellikle başlık satırından yapılır.
    kuyruk_satiri_alt = baslik_satiri
    tip_satiri = df.iloc[tip_idx] if len(df.index) > tip_idx else None

    def norm(v):
        if v is None or (isinstance(v, float) and pd.isna(v)) or pd.isna(v):
            return ""
        s = str(v).strip().lower()
        s = s.replace("ı", "i").replace("İ", "i")
        s = re.sub(r"\s+", " ", s)
        return s

    # Burada sadece GERÇEK sabit kolon başlıkları var
    SABIT_BASLIKLAR = {
        "no",
        "ref parça no",
        "ref parca no",
        "parça adı (ingilizce)",
        "parca adi (ingilizce)",
        "parça adı (i̇ngilizce)",
        "parca adi (i̇ngilizce)",
        "parça adı (türkçe)",
        "parca adi (türkçe)",
        "parça adı (turkce)",
        "parca adi (turkce)",
        "parça no",
        "parca no",
        "parça no ref",
        "parca no ref",
        "adet",
        "birim",
    }

    # ktd_col_map yine oluşturulsun
    ktd_col_map = {}
    for i, v in enumerate(baslik_satiri):
        if pd.notna(v) and str(v).strip() not in ("", "nan"):
            ktd_col_map[str(v).strip()] = i

    # sabit_bitis: SADECE gerçek sabit kolonlara göre hesaplanır
    sabit_bitis = -1
    for i, v in enumerate(baslik_satiri):
        if norm(v) in SABIT_BASLIKLAR:
            sabit_bitis = max(sabit_bitis, i)

    # hiç bulunamazsa güvenli fallback
    if sabit_bitis < 0:
        sabit_bitis = 7

    # Kuyruk olmayacak yardımcı başlıklar
    atla = {
        "kuyruk numarası",
        "kuyruk no",
        "kuyruk",
    }

    kuyruklar = []
    for col in range(sabit_bitis + 1, len(df.columns)):
        val = str(kuyruk_satiri.iloc[col]).strip() if pd.notna(kuyruk_satiri.iloc[col]) else ""
        val_norm = norm(kuyruk_satiri.iloc[col])

        if not val_norm or val_norm == "nan":
            continue

        # REV ve YP kuyruk değil; gerçek kuyruğa bağlanacak yardımcı kolonlardır.
        if val_norm in atla or val_norm in _KTD_REV_TOKENS or val_norm in _KTD_YP_TOKENS:
            continue

        ktd_tip = ""
        if tip_satiri is not None and col < len(tip_satiri):
            tip_val = tip_satiri.iloc[col]
            if pd.notna(tip_val) and str(tip_val).strip() not in ("", "nan", "None"):
                ktd_tip = str(tip_val).strip()

        # YP-YDT sistemlerinde kuyruk adından konfig tipi tespit edilir.
        # "YP-11", "YP-3" → "YP"  |  "YDT-11", "YDT-03" → "YDT"
        # "Ek Parça" veya "EK PARÇA" → "Ek Parça"
        val_upper = val.upper()
        _val_norm2 = re.sub(r"\s+", " ", val_upper.replace("İ","I").replace("Ş","S")
                    .replace("Ğ","G").replace("Ç","C").replace("Ü","U").replace("Ö","O")).strip()
        if val_upper.startswith("YDT"):
            konfig_tipi = "YDT"
        elif val_upper.startswith("YP"):
            konfig_tipi = "YP"
        elif "EK " in _val_norm2 and ("PARCA" in _val_norm2 or "PARÇA" in val_upper):
            konfig_tipi = "Ek Parça"
        elif _val_norm2.startswith("EK PARCA") or val_upper.startswith("EK PARÇA"):
            konfig_tipi = "Ek Parça"
        else:
            konfig_tipi = ""

        kuyruklar.append({
            "ad": val,
            "seri_col": col,
            "rev_col": None,
            "yp_col": None,
            "yp_cols": [],          # YENİ: birden fazla YP destekler
            "ktd_tip": ktd_tip,
            "konfig_tipi": konfig_tipi,   # YP-YDT sistemleri için
        })

    if not kuyruklar:
        son_col = max(ktd_col_map.values()) if ktd_col_map else "?"
        raise ValueError(
            f"'{sistem}' sheet'inde kuyruk numarası bulunamadı.\n"
            f"Başlık satırı son sütun indeksi: {son_col}"
        )

    # Her kuyruk bloğunun içindeki YP ve REV kolonlarını bul
    for i, kq in enumerate(kuyruklar):
        start_col = kq["seri_col"]
        end_col = kuyruklar[i + 1]["seri_col"] if i + 1 < len(kuyruklar) else len(df.columns)

        kq["sutun_sayisi"] = end_col - start_col

        for c in range(start_col + 1, end_col):
            token_ust = norm(kuyruk_satiri.iloc[c])
            token_alt = ""
            if kuyruk_satiri_alt is not None and c < len(kuyruk_satiri_alt):
                token_alt = norm(kuyruk_satiri_alt.iloc[c])

            # Öncelik üst satırda; boşsa bir alt satıra bak.
            token = token_ust or token_alt

            if token in _KTD_YP_TOKENS:
                kq["yp_cols"].append(c)
                if kq["yp_col"] is None:
                    kq["yp_col"] = c   # backward compat: ilk YP
            elif token in _KTD_REV_TOKENS:
                if kq["rev_col"] is None:   # ilk REV alınır
                    kq["rev_col"] = c

    return kuyruklar, df.iloc[data_idx:].reset_index(drop=True), ktd_col_map

def kuyruk_filtrele(parcalar, seri_col):
    def dolu(v):
        return pd.notna(v) and str(v).strip() not in ("nan", "", "NaN")
    if seri_col >= len(parcalar.columns):
        return parcalar.iloc[0:0].copy()
    return parcalar[parcalar.iloc[:, seri_col].apply(dolu)].copy()


# ════════════════════════════════════════════════════════
#  [YENİ v4] TAHMİN FONKSİYONLARI
# ════════════════════════════════════════════════════════

def _sheet_parcala(sheet_name):
    """
    Sheet adını '_' ile parçala.
    Döner: (platform_aday, sistem_aday_kisa, kalan_parcalar)
    Örnek: 'AKINCI_YKI_ASAS_ASS' → ('AKINCI', 'YKI', ['ASAS','ASS'])
    """
    parcalar = sheet_name.strip().split("_")
    platform = parcalar[0] if len(parcalar) >= 1 else ""
    sistem   = parcalar[1] if len(parcalar) >= 2 else ""
    kalan    = parcalar[2:] if len(parcalar) >= 3 else []
    return platform, sistem, kalan


def _c3_adaylar(c3_text):
    """
    [YENİ v4] C3 metninden platform ve sistem adaylarını çıkarır.
    Döner: {plat1, plat2, sis1, sis2}
    Örnek: 'AKINCI YAKIN KORUMA İSTASYONU KONFİGÜRASYON ...'
    """
    adaylar = {"plat1": "", "plat2": "", "sis1": "", "sis2": ""}
    if not c3_text:
        return adaylar

    kelimeler = c3_text.split()
    if not kelimeler:
        return adaylar

    # Platform adayları: ilk kelime, ilk iki kelime
    adaylar["plat1"] = kelimeler[0] if kelimeler else ""
    adaylar["plat2"] = " ".join(kelimeler[:2]) if len(kelimeler) >= 2 else adaylar["plat1"]

    # KONFİGÜRASYON kelimesini bul
    konfig_idx = None
    for i, k in enumerate(kelimeler):
        if "KONFİGÜRASYON" in k or "KONFIGURASYON" in k:
            konfig_idx = i
            break

    if konfig_idx and konfig_idx > 1:
        # Platform = ilk kelime (index 0)
        # Sistem = platform'dan sonra KONFİGÜRASYON'a kadar tüm kelimeler
        # Örnek: "AKINCI YER KONTROL İSTASYONU KONFİGÜRASYON..."
        #   platform = "AKINCI", sistem = "YER KONTROL İSTASYONU"
        onceki = kelimeler[1:konfig_idx]   # platform sonrası, konfig öncesi
        adaylar["sis1"] = onceki[-1] if onceki else ""                       # son kelime
        adaylar["sis2"] = " ".join(onceki[-2:]) if len(onceki) >= 2 else adaylar["sis1"]  # son 2
        adaylar["sis_tam"] = " ".join(onceki) if onceki else ""             # tümü (YENİ)
    elif konfig_idx == 1:
        # KONFİGÜRASYON hemen ikinci kelimeyse sistem adı yok
        adaylar["sis1"] = ""
        adaylar["sis2"] = ""
        adaylar["sis_tam"] = ""

    return adaylar


def tahmin_platform_sistem(sheet_name, c3_text):
    """
    [YENİ v4] Sheet adı ve C3 metninden platform/sistem tahmini üretir.
    Öncelik: Sheet adı → C3 destekleyici.
    Döner: {"platform": str, "sistem": str, "guven": str}
    """
    plat_sheet, sis_sheet, _ = _sheet_parcala(sheet_name)
    c3 = _c3_adaylar(c3_text)

    # Platform: sheet'in ilk parçası öncelikli
    platform = plat_sheet or c3["plat1"] or ""

    # Sistem: C3'ten tam isim (platform sonrası→KONFİGÜRASYON öncesi) öncelikli
    # Örnek C3: "AKINCI YER KONTROL İSTASYONU KONFİGÜRASYON..."
    #   → sistem_tam = "YER KONTROL İSTASYONU"
    sistem_kisa = sis_sheet
    sistem_tam  = c3.get("sis_tam", "")   # platform sonrası tüm kelimeler
    sistem_uzun = sistem_tam or c3.get("sis2", "") or c3.get("sis1", "") or ""

    # Öncelik: C3'ten tam isim > sheet kısa kodu
    if sistem_uzun:
        sistem = sistem_uzun
    else:
        sistem = sistem_kisa or ""

    return {
        "platform":     platform,
        "sistem":       sistem,
        "sistem_kisa":  sistem_kisa,
        "sistem_uzun":  sistem_uzun,
    }


def ktd_tum_sheetler_tara(ktd_yolu):
    """
    KTD dosyasindaki tum sheetleri tarar, tahmin ve benzersiz KTD tiplerini uretir.
    """
    sonuclar = []
    try:
        sheet_names = pd.ExcelFile(ktd_yolu).sheet_names
        for sn in sheet_names:
            c3 = ktd_c3_oku(ktd_yolu, sn)
            tahmin = tahmin_platform_sistem(sn, c3)
            ktd_tipleri = []
            try:
                kuyruklar, _, _ = ktd_sistem_oku(ktd_yolu, sn)
                gorulen = set()
                for kq in kuyruklar:
                    # Sadece dosyadan gelen ktd_tip (satır 3) kullanılır
                    kt = str(kq.get("ktd_tip", "")).strip()
                    tip_to_add = kt
                    if tip_to_add and tip_to_add not in gorulen:
                        gorulen.add(tip_to_add)
                        ktd_tipleri.append(tip_to_add)
            except Exception:
                pass
            sonuclar.append({
                "sheet_name": sn,
                "c3_text": c3,
                "tahmin_platform": tahmin["platform"],
                "tahmin_sistem": tahmin["sistem"],
                "tahmin_sis_kisa": tahmin["sistem_kisa"],
                "tahmin_sis_uzun": tahmin["sistem_uzun"],
                "ktd_tipleri": ktd_tipleri,
            })
    except Exception:
        pass
    return sonuclar



# ════════════════════════════════════════════════════════
#  [v4] FUZZY EŞLEŞTİRME — Tahmin → Config Sistemi
# ════════════════════════════════════════════════════════

def _kisaltma_skoru(kisaltma, uzun_isim):
    """
    'HA' → 'Hava Aracı', 'YKI' → 'Yer Kontrol İstasyonu' gibi
    kısaltma-uzun isim eşleştirme skoru (0-100).
    """
    k = kisaltma.upper().strip()
    u = uzun_isim.upper().strip()
    # TR normalize
    tr = str.maketrans("çÇğĞıIiİöÖşŞüÜ", "cCgGiIiIoOssuU")
    k_n = k.translate(tr)
    u_n = u.translate(tr)

    # Tam eşleşme
    if k_n == u_n:
        return 100
    # İçerme
    if k_n in u_n or u_n in k_n:
        return 85

    # Kısaltma kontrolü: baş harfler eşleşiyor mu?
    # "HA" → "HAVA ARACI": H=H, A=A → skor yüksek
    kelimeler = u_n.split()
    if kelimeler:
        bas_harfler = "".join(w[0] for w in kelimeler if w)
        if k_n == bas_harfler:
            return 90
        # Kısmi baş harf eşleşmesi
        if len(k_n) >= 2 and bas_harfler.startswith(k_n):
            return 75
        if len(k_n) >= 2 and k_n in bas_harfler:
            return 65

    # Token overlap
    k_tok = set(k_n.split())
    u_tok = set(u_n.split())
    if k_tok and u_tok:
        ortak = len(k_tok & u_tok)
        if ortak > 0:
            return int(60 * ortak / max(len(k_tok), len(u_tok)))
    return 0


def _en_yakin_sistem(tahmin, sistemler_listesi):
    """
    Tahmin edilen sistem adını, tanımlı sistem listesiyle karşılaştırır.
    Kısaltma (HA, YKI) → uzun isim (Hava Aracı, Yer Kontrol İstasyonu) eşleştirmeyi destekler.
    Eşleşme yoksa orijinal tahmini döner.
    """
    if not sistemler_listesi or not tahmin:
        return tahmin
    en_iyi, en_skor = tahmin, 0
    for s in sistemler_listesi:
        skor = _kisaltma_skoru(tahmin, s)
        if skor > en_skor:
            en_skor, en_iyi = skor, s
    return en_iyi if en_skor >= 60 else ""


def _en_yakin_platform(tahmin, platformlar_listesi):
    """Platform tahmini için basit tam/kısmi eşleşme."""
    if not platformlar_listesi or not tahmin:
        return tahmin
    t_up = tahmin.upper()
    for p in platformlar_listesi:
        if p.upper() == t_up:
            return p
    for p in platformlar_listesi:
        if t_up.startswith(p.upper()) or p.upper().startswith(t_up):
            return p
    return tahmin


def _excel_val(v):
    """Excel'den okunan sayısal/metin değeri temiz string'e çevirir. '123.0' → '123'"""
    s = str(v).strip()
    try:
        f = float(s)
        if f == int(f):
            return str(int(f))
    except (ValueError, TypeError, OverflowError):
        pass
    return s


def ktd_seri_analizi(yol, sheet_name):
    """
    Her kuyruk sütunundaki tüm satırları tarar (filtre yok).
    Aynı (Parça No, Seri No) çifti farklı kuyruklarda → çakışma.
    TBD / placeholder değerleri atlanır.
    KTD'deki sıra korunur.
    """
    TBD_VALS = {"tbd", "tbs", "-", "--", "---", "n/a", "na", "bilinmiyor", "none", "null"}

    kuyruklar, parcalar, ktd_col_map = ktd_sistem_oku(yol, sheet_name)

    parca_no_col = None
    for baslik, idx in ktd_col_map.items():
        if "parça no" in baslik.lower() and "ref" not in baslik.lower():
            parca_no_col = idx
            break

    index = {}

    for kq in kuyruklar:
        kuyruk_ad = kq.get("ad", "")
        seri_col  = kq.get("seri_col")
        if seri_col is None:
            continue
        for satir_idx, (_, row) in enumerate(parcalar.iterrows(), 1):
            if seri_col >= len(row):
                continue
            seri_val = _excel_val(row.iloc[seri_col])
            if not seri_val or seri_val.lower() in ("nan", "none", ""):
                continue
            if seri_val.strip().lower() in TBD_VALS or "atanacak" in seri_val.lower():
                continue
            if parca_no_col is not None and parca_no_col < len(row):
                parca_no_val = _excel_val(row.iloc[parca_no_col])
            else:
                parca_no_val = ""
            if not parca_no_val or parca_no_val.lower() in ("nan", "none", ""):
                continue

            key = (_normalize_key(parca_no_val), _normalize_key(seri_val))
            if key not in index:
                index[key] = {"parca_no": parca_no_val, "seri_no": seri_val,
                              "kuyruklar": {}, "ilk_satir": satir_idx}
            index[key]["kuyruklar"].setdefault(kuyruk_ad, []).append(satir_idx)

    # Sadece FARKLI kuyruklarda görülenler, KTD sırasıyla
    cakismalar = []
    for entry in sorted(index.values(), key=lambda x: x["ilk_satir"]):
        kuyruk_grp = entry["kuyruklar"]
        if len(kuyruk_grp) < 2:
            continue
        cakismalar.append({
            "parca_no": entry["parca_no"],
            "seri_no":  entry["seri_no"],
            "toplam":   sum(len(v) for v in kuyruk_grp.values()),
            "kuyruklar": [
                {"kuyruk_ad": kad, "satirlar": satirlar}
                for kad, satirlar in kuyruk_grp.items()  # kuyruk ekleme sırasıyla
            ],
        })

    return cakismalar


