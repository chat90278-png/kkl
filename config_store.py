import os
import json
import pandas as pd

from core_utils import uygulama_klasoru, sablon_id_uret, _safe_text, _normalize_key, _tr_norm

CONFIG_PATH = os.path.join(uygulama_klasoru(), "kkl_config.json")


def cfg_oku():
    """Config dosyasını okur. Eski formatları normalize eder."""
    BOS = {"platformlar": [], "sistemler": {}, "son_ayarlar": {}, "sablonlar": [], "tipler": {}, "ikame_gruplari": [], "urunler": []}
    try:
        if not os.path.exists(CONFIG_PATH):
            return dict(BOS)
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            d = json.load(f)

        platlar = d.get("platformlar", [])
        if isinstance(platlar, list) and platlar and isinstance(platlar[0], dict):
            platlar = [p.get("platform", str(p)) for p in platlar]
        if not isinstance(platlar, list):
            platlar = []
        d["platformlar"] = platlar

        sis = d.get("sistemler", {})
        if not isinstance(sis, dict):
            sis = {}
        for k, v in list(sis.items()):
            if not isinstance(v, list):
                sis[k] = []
        d["sistemler"] = sis

        tipler = d.get("tipler", {})
        if not isinstance(tipler, dict):
            tipler = {}
        temiz_tipler = {}
        for k, v in list(tipler.items()):
            if not isinstance(v, list):
                v = []
            uniq = []
            for item in v:
                s = str(item).strip()
                if s and s not in uniq:
                    uniq.append(s)
            temiz_tipler[str(k)] = uniq
        d["tipler"] = temiz_tipler

        urunler = d.get("urunler", [])
        if not isinstance(urunler, list):
            urunler = []
        temiz_urunler = []
        gorulen_pn = set()
        for item in urunler:
            if not isinstance(item, dict):
                continue
            parca_no = str(item.get("parca_no", "")).strip()
            ad_tr = str(item.get("ad_tr", "")).strip()
            ad_en = str(item.get("ad_en", "")).strip()
            nk = _normalize_key(parca_no)
            if not nk or not ad_tr or not ad_en or nk in gorulen_pn:
                continue
            gorulen_pn.add(nk)
            temiz_urunler.append({
                "id": str(item.get("id") or sablon_id_uret()),
                "parca_no": parca_no,
                "ad_tr": ad_tr,
                "ad_en": ad_en,
                "nsn": str(item.get("nsn", "")).strip(),
                "uretici_kodu": str(item.get("uretici_kodu", "")).strip(),
                "birim": str(item.get("birim", "")).strip() or "Adet",
                "aktif": bool(item.get("aktif", True)),
            })
        d["urunler"] = temiz_urunler

        ikame_gruplari = d.get("ikame_gruplari", [])
        if not isinstance(ikame_gruplari, list):
            ikame_gruplari = []
        temiz_gruplar = []
        kullanilan = set()
        for grp in ikame_gruplari:
            if not isinstance(grp, dict):
                continue
            parcalar = []
            for item in grp.get("parcalar", []):
                s = str(item).strip()
                nk = _normalize_key(s)
                if s and nk and nk not in kullanilan:
                    parcalar.append(s)
                    kullanilan.add(nk)
            if len(parcalar) >= 2:
                temiz_gruplar.append({
                    "id": str(grp.get("id") or sablon_id_uret()),
                    "ad": str(grp.get("ad") or f"Grup {len(temiz_gruplar)+1}").strip(),
                    "parcalar": parcalar,
                    "aktif": bool(grp.get("aktif", True)),
                })
        d["ikame_gruplari"] = temiz_gruplar

        if not isinstance(d.get("son_ayarlar"), dict):
            d["son_ayarlar"] = {}

        sablonlar = d.get("sablonlar", [])
        if not isinstance(sablonlar, list):
            sablonlar = []
        temiz = []
        for item in sablonlar:
            if isinstance(item, dict) and item.get("dosya_yolu"):
                item.setdefault("id", "")
                item.setdefault("platform", "")
                item.setdefault("sistem", "")
                item.setdefault("tip", "")
                item.setdefault("aktif", True)
                item.setdefault("ozet", {})
                mm = str(item.get("miktar_modu", "bagimli")).strip().lower()
                item["miktar_modu"] = "bagimsiz" if mm == "bagimsiz" else "bagimli"
                temiz.append(item)
        d["sablonlar"] = temiz

        profiller = d.get("ktd_esleme_profilleri", [])
        if not isinstance(profiller, list):
            profiller = []
        d["ktd_esleme_profilleri"] = [p for p in profiller if isinstance(p, dict)]

        for k, v in BOS.items():
            d.setdefault(k, v if not isinstance(v, dict) else dict(v))
        return d
    except Exception:
        pass
    return dict(BOS)


def cfg_kaydet(cfg):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def tip_key(platform, sistem):
    return f"{platform.strip()}|{sistem.strip()}"


def tip_listesi_getir(cfg, platform, sistem):
    """Tip listesini doğrudan kayıtlı şablonlardan türetir."""
    p_norm = _tr_norm(platform) if platform else ""
    s_norm = _tr_norm(sistem) if sistem else ""
    tipler = []
    for kayit in cfg.get("sablonlar", []):
        if not kayit.get("aktif", True):
            continue
        if _tr_norm(kayit.get("platform", "")) == p_norm and _tr_norm(kayit.get("sistem", "")) == s_norm:
            tip = str(kayit.get("tip", "")).strip()
            if tip and tip not in tipler:
                tipler.append(tip)
    return sorted(tipler)


def _ikame_grubu_bul(cfg, part_no):
    hedef = _normalize_key(part_no)
    if not hedef:
        return None
    for grp in cfg.get("ikame_gruplari", []):
        if not grp.get("aktif", True):
            continue
        normlar = {_normalize_key(x) for x in grp.get("parcalar", [])}
        if hedef in normlar:
            return grp
    return None


def ikame_adaylari_getir(cfg, part_no):
    grp = _ikame_grubu_bul(cfg, part_no)
    if not grp:
        return []
    hedef = _normalize_key(part_no)
    return [x for x in grp.get("parcalar", []) if _normalize_key(x) != hedef]


def urun_getir(cfg, parca_no):
    hedef = _normalize_key(parca_no)
    if not hedef:
        return None
    for urun in cfg.get("urunler", []):
        if _normalize_key(urun.get("parca_no", "")) == hedef:
            return urun
    return None


def urun_gorunum(urun):
    if not urun:
        return ""
    return f"{urun.get('parca_no','')} | {urun.get('ad_tr','')} | {urun.get('ad_en','')}"


def urun_arama_sonuclari(cfg, sorgu, limit=30):
    sorgu = _normalize_key(sorgu)
    urunler = [u for u in cfg.get("urunler", []) if u.get("aktif", True)]
    if not sorgu:
        return [urun_gorunum(u) for u in urunler[:limit]]
    tam_pno, bas_pno, iceren, diger = [], [], [], []
    for u in urunler:
        pno = _normalize_key(u.get("parca_no", ""))
        tr  = _normalize_key(u.get("ad_tr", ""))
        en  = _normalize_key(u.get("ad_en", ""))
        gor = urun_gorunum(u)
        if pno == sorgu:
            tam_pno.append(gor)
        elif pno.startswith(sorgu):
            bas_pno.append(gor)
        elif sorgu in pno or sorgu in tr or sorgu in en:
            iceren.append(gor)
        else:
            tokens = [t for t in sorgu.split() if t]
            full = " ".join([pno, tr, en])
            if tokens and all(t in full for t in tokens):
                diger.append(gor)
    sonuc = []
    for grp in (tam_pno, bas_pno, iceren, diger):
        for x in grp:
            if x not in sonuc:
                sonuc.append(x)
            if len(sonuc) >= limit:
                return sonuc
    return sonuc


def urun_ekle_veya_guncelle(cfg, parca_no, ad_tr, ad_en, nsn="", uretici_kodu="", birim="Adet", save_cfg=True):
    parca_no = str(parca_no).strip()
    ad_tr    = str(ad_tr).strip()
    ad_en    = str(ad_en).strip()
    birim    = str(birim).strip() or "Adet"
    if not parca_no or not ad_tr or not ad_en:
        raise ValueError("Parça No, Ürün Adı TR ve Ürün Adı EN zorunludur.")
    mevcut = urun_getir(cfg, parca_no)
    if mevcut:
        mevcut["ad_tr"] = ad_tr
        mevcut["ad_en"] = ad_en
        mevcut["nsn"] = str(nsn).strip()
        mevcut["uretici_kodu"] = str(uretici_kodu).strip()
        mevcut["birim"] = birim
        mevcut["aktif"] = True
        if save_cfg:
            cfg_kaydet(cfg)
        return False, mevcut
    yeni = {
        "id": sablon_id_uret(),
        "parca_no": parca_no,
        "ad_tr": ad_tr,
        "ad_en": ad_en,
        "nsn": str(nsn).strip(),
        "uretici_kodu": str(uretici_kodu).strip(),
        "birim": birim,
        "aktif": True,
    }
    cfg.setdefault("urunler", []).append(yeni)
    if save_cfg:
        cfg_kaydet(cfg)
    return True, yeni


def urunleri_excelden_ice_aktar(cfg, dosya_yolu):
    df = pd.read_excel(dosya_yolu, dtype=str).fillna("")
    col_map = {_normalize_key(c): c for c in df.columns}
    def col(*alts):
        for a in alts:
            k = _normalize_key(a)
            if k in col_map:
                return col_map[k]
        return None
    c_pno = col("Parça No", "PARÇA NO", "parca_no")
    c_tr  = col("Ürün Adı TR", "Parça Adı (TR)", "PARÇA ADI(TR)", "parca_adi_tr")
    c_en  = col("Ürün Adı EN", "Parça Adı (EN)", "PARÇA ADI (EN)", "parca_adi_en")
    c_nsn = col("NSN", "nsn")
    c_urt = col("Üretici Kodu", "Parça No REF", "uretici_kodu")
    c_birim = col("Birim", "BİRİM", "BIRIM", "birim", "unit", "Ölçü Birimi", "Olcu Birimi")
    if not all([c_pno, c_tr, c_en]):
        raise ValueError("Excel'de Parça No, Ürün Adı TR ve Ürün Adı EN kolonları zorunludur.")
    eklendi = guncellendi = atlandi = 0
    for _, rec in df.iterrows():
        pno   = str(rec.get(c_pno, "")).strip()
        tr    = str(rec.get(c_tr,  "")).strip()
        en    = str(rec.get(c_en,  "")).strip()
        birim = str(rec.get(c_birim, "")).strip() if c_birim else "Adet"
        if not pno or not tr or not en:
            atlandi += 1
            continue
        yeni, _urun = urun_ekle_veya_guncelle(
            cfg, pno, tr, en,
            nsn=str(rec.get(c_nsn, "")).strip() if c_nsn else "",
            uretici_kodu=str(rec.get(c_urt, "")).strip() if c_urt else "",
            birim=birim or "Adet",
            save_cfg=False,
        )
        if yeni:
            eklendi += 1
        else:
            guncellendi += 1
    return {"eklendi": eklendi, "guncellendi": guncellendi, "atlandi": atlandi}
