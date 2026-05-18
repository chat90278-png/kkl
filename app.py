# -*- coding: utf-8 -*-
"""
KKL Üretici — GUI entry point.
Tüm iş mantığı modüllere taşınmıştır; bu dosya yalnızca GUI kodunu içerir.
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import os, sys, json, copy, re, shutil, base64, unicodedata, hashlib, threading, queue, time
from io import BytesIO
from datetime import datetime
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _DND_BACKEND = "tkinterdnd2"
except Exception:
    DND_FILES = None
    TkinterDnD = None
    _DND_BACKEND = None

import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import Rule, FormatObject, IconSet
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from PIL import Image, ImageTk

# ── Modül importları ──────────────────────────────────────
from core_utils import (
    _safe_text, _temizle, _normalize_key, header_normalize,
    _tr_norm, uygulama_klasoru, sablon_id_uret, _PLACEHOLDER_VALUES,
)
from config_store import (
    cfg_oku, cfg_kaydet, tip_key, tip_listesi_getir,
    _ikame_grubu_bul, ikame_adaylari_getir,
    urun_getir, urun_gorunum, urun_arama_sonuclari,
    urun_ekle_veya_guncelle, urunleri_excelden_ice_aktar,
)
from ktd_services import (
    ktd_sistemler, ktd_c3_oku, ktd_sistem_oku, kuyruk_filtrele,
    tahmin_platform_sistem, ktd_tum_sheetler_tara,
    _en_yakin_sistem, _en_yakin_platform, ktd_seri_analizi,
)
from output_services import (
    PARAMETRELER, UNITE_YAPSAL_ALTI_DV, SABLON_MIKTAR_MODLARI,
    Q_CF_RENK, KTD_KKL_ESLEME, OUTPUT_TEMPLATE_B64,
    _style_snap, _uygula_stil, cf_ekle,
    _embedded_output_workbook, output_snapshot, _row_val,
    extract_ktd_items, _ktd_item_identity, _ktd_item_match_type,
    resolve_substitute_serial, _next_available_physical_match,
    _match_template_to_ktd,
    veri_hazirla, uretim_istatistikleri, kkl_olustur,
)
# ── Eski output_services sürümlerinde olmayabilecek fonksiyonlar ─────
try:
    from output_services import _seri_cozum_uygula
except ImportError:
    def _seri_cozum_uygula(parcalar, ktd_col_map, seri_col, kuyruk_ad, cakisma_map):
        """Fallback: çakışma çözümü bu sürümde yok, orijinal DataFrame döner."""
        return parcalar

try:
    from output_services import _yp_ydt_tartismalı_bul
except ImportError:
    def _yp_ydt_tartismalı_bul(parcalar, seri_col):
        """Fallback: YP-YDT özelliği bu output_services sürümünde yok."""
        return {}

# ── veri_hazirla uyumluluk sarıcısı ──────────────────────────────────
# Eski output_services sürümleri sistem_turu / tartismalı_kararlar
# parametrelerini tanımıyor; inspect ile kontrol edip güvenli çağrı yapar.
import inspect as _inspect
_veri_hazirla_params = set(_inspect.signature(veri_hazirla).parameters.keys())

def _veri_hazirla_compat(template_parts, parcalar, ktd_col_map,
                          seri_col, rev_col, cfg=None,
                          miktar_modu="bagimli", sistem_turu=None,
                          tartismalı_kararlar=None):
    """veri_hazirla çağrısını eski/yeni API'ye uyumlu şekilde yapar."""
    kwargs = dict(cfg=cfg, miktar_modu=miktar_modu)
    if "sistem_turu" in _veri_hazirla_params:
        kwargs["sistem_turu"] = sistem_turu
    if "tartismalı_kararlar" in _veri_hazirla_params:
        kwargs["tartismalı_kararlar"] = tartismalı_kararlar
    return veri_hazirla(template_parts, parcalar, ktd_col_map,
                        seri_col, rev_col, **kwargs)

from conversion_services import (
    build_output_title, build_output_ust_baslik,
)
from template_services import (
    sablon_bul, sablon_ekle_veya_guncelle, sablon_sil, sablon_snapshot,
    sablon_cakisma_kontrol, sablon_dogrula, sablon_dogrula_detayli,
    referans_sablon_oku, REFERANS_ZORUNLU_BASLIKLAR,
    excel_template_import, save_imported_templates,
    build_bulk_import_test_summary,
    urun_kartlarini_sablondan_guncelle,
)
from import_services import (
    import_urunler_from_excel, import_ikame_gruplari_from_excel,
    import_urun_ve_ikame_from_excel,
)
from theme import S, RoundScrollbar, _ttk_stil, _solid_entry, _save_example_excel
from performance_metrics import PerformanceRun, format_bytes, format_duration
from analysis_service import (
    hizli_on_analiz, blok_onizleme,
    profil_kaydet_cfg, profil_yukle, profil_test_simule,
    DEFAULT_SATIR_AYARLARI, BLOK_BOYUTU_VARSAYILAN,
    max_blok_sayisi, cache_temizle as analiz_cache_temizle,
    STATUS_PENDING, STATUS_AUTO_ACCEPTED,
    STATUS_MANUAL_SELECTED, STATUS_IGNORED,
    normalize_status, col_letter_of,
)

CONFIG_PATH = os.path.join(uygulama_klasoru(), "kkl_config.json")

def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = uygulama_klasoru()
    return os.path.join(base_path, relative_path)

# ── Windows yerel DnD (tkinterdnd2 yoksa fallback) ──────────────
_WIN_DND_AVAILABLE = False
_win_dnd_callbacks = {}  # hwnd → callback_fn
_win_dnd_refs = []       # prevent GC

try:
    import ctypes
    import ctypes.wintypes as _wt
    if sys.platform == "win32":
        _WIN_DND_AVAILABLE = True
except Exception:
    pass

def _win_dnd_setup(tk_root):
    """
    Tek seferlik: ana pencereye WM_DROPFILES subclass ekler.
    tk_root.after() ile çağrılmalı (winfo_id hazır olmalı).
    """
    if not _WIN_DND_AVAILABLE:
        return False
    try:
        hwnd = tk_root.winfo_id()

        # DragAcceptFiles — pencere dosya kabul etsin
        ctypes.windll.shell32.DragAcceptFiles(hwnd, True)

        # 64-bit uyumlu WNDPROC tipi
        if ctypes.sizeof(ctypes.c_void_p) == 8:
            LRESULT = ctypes.c_int64
            WPARAM  = ctypes.c_uint64
            LPARAM  = ctypes.c_int64
            SetWindowLongPtr = ctypes.windll.user32.SetWindowLongPtrW
        else:
            LRESULT = ctypes.c_long
            WPARAM  = ctypes.c_uint
            LPARAM  = ctypes.c_long
            SetWindowLongPtr = ctypes.windll.user32.SetWindowLongW

        WNDPROC = ctypes.WINFUNCTYPE(LRESULT, _wt.HWND, _wt.UINT, WPARAM, LPARAM)
        CallWindowProc = ctypes.windll.user32.CallWindowProcW
        CallWindowProc.restype = LRESULT
        CallWindowProc.argtypes = [ctypes.c_void_p, _wt.HWND, _wt.UINT, WPARAM, LPARAM]

        WM_DROPFILES = 0x0233
        GWLP_WNDPROC = -4

        old_proc = [None]

        def wndproc(hwnd_w, msg, wparam, lparam):
            if msg == WM_DROPFILES:
                try:
                    buf = ctypes.create_unicode_buffer(1024)
                    count = ctypes.windll.shell32.DragQueryFileW(wparam, 0xFFFFFFFF, None, 0)
                    if count > 0:
                        ctypes.windll.shell32.DragQueryFileW(wparam, 0, buf, 1024)
                        yol = buf.value.strip()
                        if yol:
                            # Tüm kayıtlı callback'leri çağır
                            for cb in _win_dnd_callbacks.values():
                                try:
                                    cb(yol)
                                except Exception:
                                    pass
                    ctypes.windll.shell32.DragFinish(wparam)
                except Exception:
                    pass
                return 0
            return CallWindowProc(old_proc[0], hwnd_w, msg, wparam, lparam)

        wndproc_ptr = WNDPROC(wndproc)
        _win_dnd_refs.append(wndproc_ptr)  # prevent GC

        SetWindowLongPtr.restype = ctypes.c_void_p
        SetWindowLongPtr.argtypes = [_wt.HWND, ctypes.c_int, ctypes.c_void_p]
        old_proc[0] = SetWindowLongPtr(hwnd, GWLP_WNDPROC, wndproc_ptr)

        return True
    except Exception as e:
        print(f"[DnD] Windows fallback başarısız: {e}")
        return False

def _win_dnd_register_callback(name, callback_fn):
    """Bir callback kaydeder. _win_dnd_setup başarılıysa hepsi çağrılır."""
    _win_dnd_callbacks[name] = callback_fn



class KKLApp(TkinterDnD.Tk if TkinterDnD else tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("KKL Üretici")

        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("KKL.Uretici.App")
        except Exception:
            pass

        logo_path = resource_path("logo.png")
        ico_path = resource_path("app_icon.ico")

        self.logo_img = None
        try:
            if os.path.exists(logo_path):
                img = Image.open(logo_path).convert("RGBA")
                img.thumbnail((132, 132), Image.LANCZOS)
                self.logo_img = ImageTk.PhotoImage(img)
        except Exception:
            self.logo_img = None
        try:
            if os.path.exists(ico_path):
                self.iconbitmap(ico_path)
        except Exception:
            pass

        try:
            icon_img = Image.open(logo_path).convert("RGBA")
            icon_img.thumbnail((256, 256), Image.LANCZOS)
            self.window_icon_img = ImageTk.PhotoImage(icon_img)
            self.iconphoto(True, self.window_icon_img)
        except Exception:
            pass
        # Ekran boyutuna göre uyarla
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w = min(1280, max(1024, int(sw * 0.88)))
        h = min(860,  max(700,  int(sh * 0.90)))
        self.geometry(f"{w}x{h}")
        self.minsize(960, 660)
        self.configure(bg=S.BG)
        _ttk_stil()

        self.cfg         = cfg_oku()
        self.snap        = None        # Manuel seçilen şablon snap'ı (opsiyonel)
        self.kuyruk_vars = {}
        # [YENİ v4.1] Şablon snap cache: {dosya_yolu: snap} — aynı dosyayı tekrar okumamak için
        self._snap_cache  = {}
        # [OPTİMİZASYON] Seri analizi cache: {(ktd_yolu, sheet_name): cakismalar}
        # ktd_seri_analizi her önizlemede Excel okur; cache ile tek seferlik yapılır
        self._seri_analizi_cache = {}
        # Önizleme iptal token — arka plan thread'i bayatlayan sonuçları göndermez
        self._preview_token = 0
        # Çalışma zamanı ölçümleri: KTD okuma, analiz ve KKL üretim performansı
        self._perf = None

        # StringVar'lar
        self.v_ktd    = tk.StringVar()
        self.v_sablon = tk.StringVar()  # geriye uyumluluk için korunuyor
        self.v_cikti  = tk.StringVar()
        self.v_tip    = tk.StringVar()

        # [YENİ v4] Sheet satır veri yapısı
        # Her eleman: {sheet_name, c3_text, tahmin_platform, tahmin_sistem,
        #              v_dahil(BoolVar), v_platform(StringVar), v_sistem(StringVar)}
        self._sheet_satirlari = []

        # [GÜNCELLEME v4] Sistem verileri: key=sheet_name
        # Değer içinde nihai_platform, nihai_sistem de var
        self._secili_sheets    = []   # [{sheet_name, nihai_platform, nihai_sistem}, ...]
        self._secili_sistemler = []   # sheet_name listesi (kuyruk/üretim için)
        self._sistem_verileri  = {}
        self._secili_kuyruklar = []
        self._uretim_queue = queue.Queue()
        self._uretim_thread = None
        self._uretim_running = False
        self._uretim_durdur_flag = False  # kullanıcı durdurma isteği
        # 4 haneli karar sakla: {"sheet::kuyruk": {değer: "adet"|"seri"}}
        self._4hane_kararlar: dict = {}
        # Pause/Resume için Event: set=devam, clear=bekle
        self._uretim_devam_event = threading.Event()
        self._uretim_devam_event.set()  # başlangıçta çalışır durumda

        self._arayuz()

        # Windows DnD fallback: pencere oluştuktan sonra subclass ekle
        if _WIN_DND_AVAILABLE and not DND_FILES:
            self.after(500, lambda: _win_dnd_setup(self))

    # ────────────────────────────────────────────────────
    def _arayuz(self):
        ct = ttk.Frame(self, style="App.TFrame")
        ct.pack(fill="both", expand=True)
        self._sol_panel(ct)
        self.sag = ttk.Frame(ct, style="App.TFrame")
        self.sag.pack(side="left", fill="both", expand=True)
        self.sayfalar = {
            "1": self._sayfa1(),
            "2": self._sayfa2(),
            "3": self._sayfa3(),
            "4": self._sayfa4(),
        }
        self._erisilen_adim = 1   # kullanıcının ulaştığı en yüksek adım
        self._sayfa_goster("1")

    # ── Sol adım göstergesi ─────────────────────────────
    def _sol_panel(self, eb):
        pnl = tk.Frame(eb, bg=S.NAV_BG, width=214)
        pnl.pack(side="left", fill="y")
        pnl.pack_propagate(False)
        brand = tk.Frame(pnl, bg=S.NAV_BG)
        brand.pack(fill="x", pady=(22, 24))

        if self.logo_img:
            tk.Label(brand, image=self.logo_img, bg=S.NAV_BG).pack(anchor="center")
        else:
            tk.Label(
                brand,
                text="KTD\nKKL",
                bg=S.NAV_BG,
                fg="#FFFFFF",
                font=("Segoe UI", 22, "bold"),
                justify="center",
            ).pack(anchor="center")

        tk.Label(
            brand,
            text="KKL Üretici",
            bg=S.NAV_BG,
            fg="#FFFFFF",
            font=("Segoe UI", 15, "bold"),
        ).pack(anchor="center", pady=(10, 2))

        tk.Label(
            brand,
            text="Dönüştürme aracı",
            bg=S.NAV_BG,
            fg="#9EB0C8",
            font=("Segoe UI", 8),
        ).pack(anchor="center")
        adimlar = [
            ("1", "Veri Yükleme"),
            ("2", "Eşleştirme"),
            ("3", "Önizleme"),
            ("4", "Oluştur"),
        ]
        self._adim_w = {}
        for num, metin in adimlar:
            f = tk.Frame(pnl, bg=S.NAV_BG, padx=10, pady=8, cursor="hand2")
            f.pack(fill="x", padx=12, pady=3)
            dot = tk.Label(f, text=num, bg=S.NAV_SURFACE, fg="#CFE0F8",
                           font=("Segoe UI", 8, "bold"), width=2, pady=3)
            dot.pack(side="left", padx=(0, 10))
            lbl = tk.Label(f, text=metin, bg=S.NAV_BG, fg="#9EB0C8",
                           font=("Segoe UI", 10), anchor="w")
            lbl.pack(side="left")
            self._adim_w[num] = (dot, lbl)
            # Tıklama: sadece daha önce ulaşılmış adımlara dön
            def _nav_click(e, n=num):
                if int(n) <= self._erisilen_adim:
                    self._sayfa_goster(n)
            def _nav_enter(e, n=num, frame=f):
                if int(n) <= getattr(self, "_erisilen_adim", 1):
                    frame.config(bg="#1E3550")
                    for w in frame.winfo_children():
                        try: w.config(bg="#1E3550")
                        except: pass
            def _nav_leave(e, n=num, frame=f):
                frame.config(bg=S.NAV_BG)
                for w in frame.winfo_children():
                    try: w.config(bg=S.NAV_BG)
                    except: pass
            f.bind("<Button-1>", _nav_click)
            dot.bind("<Button-1>", _nav_click)
            lbl.bind("<Button-1>", _nav_click)
            f.bind("<Enter>", _nav_enter)
            f.bind("<Leave>", _nav_leave)
        self._adim_guncelle("1")

        # Tanımlamalar butonu (sol panelin altı)
        tk.Frame(pnl, bg=S.NAV_BG).pack(fill="both", expand=True)
        tk.Frame(pnl, bg="#20344E", height=1).pack(fill="x", padx=14, pady=(0, 8))
        tanim_btn = tk.Label(
            pnl, text="⚙  Tanımlamalar",
            bg=S.NAV_BG, fg="#B8C7DA",
            font=("Segoe UI", 9), cursor="hand2", padx=18, pady=10, anchor="w")
        tanim_btn.pack(fill="x")
        tanim_btn.bind("<Enter>",  lambda e: tanim_btn.config(fg="#FFFFFF"))
        tanim_btn.bind("<Leave>",  lambda e: tanim_btn.config(fg="#B8C7DA"))
        tanim_btn.bind("<Button-1>", lambda e: self._tanimlamalar_dialog())

    def _adim_guncelle(self, aktif):
        for i, num in enumerate(["1", "2", "3", "4"]):
            d, l = self._adim_w[num]
            idx  = ["1", "2", "3", "4"].index(aktif)
            if i < idx:
                d.config(bg="#16314B", fg="#BFE3C6")
                l.config(fg="#D7E3F2")
            elif i == idx:
                d.config(bg=S.ACC, fg="#FFFFFF")
                l.config(fg="#FFFFFF")
            else:
                d.config(bg=S.NAV_SURFACE, fg="#8FA4BC")
                l.config(fg="#8FA4BC")

    def _sayfa_goster(self, num):
        for s in self.sayfalar.values():
            s.pack_forget()
        self.sayfalar[num].pack(fill="both", expand=True, padx=22, pady=18)
        self._adim_guncelle(num)
        if hasattr(self, "_erisilen_adim"):
            self._erisilen_adim = max(self._erisilen_adim, int(num))

    def _ui_page_shell(self, title, description):
        page = ttk.Frame(self.sag, style="App.TFrame")
        self._ui_page_header(page, title, description).pack(
            fill="x", padx=S.SPACE_4, pady=(S.SPACE_4, 0))
        body = tk.Frame(page, bg=S.APP_BG)
        body.pack(fill="both", expand=True, padx=S.SPACE_4, pady=(0, S.SPACE_4))
        return page, body

    def _ui_page_header(self, parent, title, description=""):
        wrap = tk.Frame(parent, bg=S.APP_BG)
        tk.Label(
            wrap, text="ASAMA / PIPELINE",
            bg=S.APP_BG, fg="#7B8BA3", font=S.EYEBROW
        ).pack(anchor="w", pady=(0, 4))
        ttk.Label(wrap, text=title, style="PageTitle.TLabel").pack(anchor="w")
        if description:
            ttk.Label(wrap, text=description, style="PageDesc.TLabel").pack(anchor="w", pady=(6, 0))
        return wrap

    def _ui_form_section(self, parent, title=None):
        shell = tk.Frame(parent, bg=S.APP_BG)
        card = tk.Frame(shell, bg=S.SURFACE, bd=1, relief="solid", highlightthickness=0,
                        padx=S.CARD_PAD_X, pady=S.CARD_PAD_Y)
        card.pack(fill="both", expand=True)
        if title:
            tk.Label(card, text=title, bg=S.SURFACE, fg=S.TXT_D, font=S.SECTION_TITLE).pack(anchor="w", pady=(0, 12))
        return shell

    def _ui_field_row(self, parent, label, variable, button_text=None, button_cmd=None, read_only=False):
        wrap = tk.Frame(parent, bg=S.SURFACE)
        tk.Label(wrap, text=label, bg=S.SURFACE, fg=S.TXT_D, font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 8))
        row = tk.Frame(wrap, bg=S.SURFACE)
        row.pack(fill="x")
        ent = tk.Entry(
            row, textvariable=variable, bg="#EEF2F6", fg=S.TXT_L, font=("Segoe UI", 10),
            insertbackground=S.TXT_L, relief="flat", bd=0, highlightthickness=1,
            highlightbackground="#E7EDF4", highlightcolor=S.ACC,
            readonlybackground="#EEF2F6", disabledforeground=S.TXT_L,
            state="readonly" if read_only else "normal"
        )
        ent.pack(side="left", fill="x", expand=True, ipady=10, ipadx=10)
        if button_text and button_cmd:
            ttk.Button(row, text=button_text, style="SecondaryLight.TButton",
                       command=button_cmd).pack(side="left", padx=(10, 0))
        return wrap, ent

    def _ui_list_panel(self, parent, title=None):
        shell = tk.Frame(parent, bg=S.APP_BG)
        card = tk.Frame(shell, bg=S.SURFACE, bd=1, relief="solid", highlightthickness=0)
        card.pack(fill="both", expand=True)
        if title:
            tk.Label(card, text=title, bg=S.SURFACE, fg=S.TXT_D, font=S.SECTION_TITLE,
                     padx=16, pady=14).pack(anchor="w")
        body = tk.Frame(card, bg=S.SURFACE)
        body.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        return shell, body

    def _ui_status_pill(self, parent, text, tone="default"):
        tone_map = {
            "default": ("#F2F5F8", S.SUB_D),
            "accent": ("#E8F0FF", S.ACC2),
            "ok": ("#EAF7EF", S.OK),
            "warn": ("#FFF4E8", S.WARN),
        }
        bg, fg = tone_map.get(tone, tone_map["default"])
        return tk.Label(parent, text=text, bg=bg, fg=fg, font=("Segoe UI", 7, "bold"),
                        padx=10, pady=4)

    def _ui_empty_state(self, parent, text):
        return tk.Label(parent, text=text, bg=S.SURFACE, fg=S.SUB_D, font=("Segoe UI", 10), pady=18, justify="center")

    def _confirm(self, title, message, parent=None):
        return messagebox.askyesno(title, message, parent=parent or self)

    def _combobox_autocomplete_bind(self, combo, search_fn, min_chars=1):
        state = {"posted": False}

        def _close_dropdown(_event=None):
            try:
                combo.tk.call("ttk::combobox::Unpost", combo)
            except Exception:
                try:
                    combo.tk.eval(f"ttk::combobox::Unpost {combo}")
                except Exception:
                    pass
            state["posted"] = False

        def _open_dropdown_keep_cursor():
            try:
                combo.tk.call("ttk::combobox::Post", combo)
                state["posted"] = True
            except Exception:
                try:
                    combo.tk.eval(f"ttk::combobox::Post {combo}")
                    state["posted"] = True
                except Exception:
                    try:
                        combo.event_generate("<Down>")
                        state["posted"] = True
                    except Exception:
                        return

            try:
                combo.focus_set()
                combo.icursor(tk.END)
                combo.selection_clear()
            except Exception:
                pass

        def _refresh(_event=None):
            text = combo.get().strip()
            if len(text) < min_chars:
                combo.configure(values=[])
                _close_dropdown()
                return
            try:
                vals = search_fn(text) or []
            except Exception:
                vals = []
            combo.configure(values=vals)
            if vals:
                combo.after_idle(_open_dropdown_keep_cursor)
            else:
                _close_dropdown()

        def _selected(_event=None):
            _close_dropdown()

        def _click(_event=None):
            combo.after_idle(_refresh)

        combo.bind("<KeyRelease>", _refresh, add="+")
        combo.bind("<<ComboboxSelected>>", _selected, add="+")
        combo.bind("<Escape>", _close_dropdown, add="+")
        combo.bind("<Button-1>", _click, add="+")

    def _refresh_ktd_preview_state(self, row_count=0):
        if hasattr(self, "ktd_preview_empty"):
            self.ktd_preview_empty.lift() if row_count == 0 else self.ktd_preview_empty.lower()
        if hasattr(self, "ktd_preview_count"):
            self.ktd_preview_count.config(text=f"{row_count} kayit bulundu" if row_count else "0 kayit bulundu")

    def _ktd_drop_preview(self, file_path, target_tree=None, status_var=None):
        if not file_path or not os.path.isfile(file_path):
            if status_var is not None:
                status_var.set("Geçersiz dosya yolu.")
            return
        try:
            preview_started = time.perf_counter()
            xls = pd.ExcelFile(file_path)
            sheet_names = xls.sheet_names
            tahminler = {x.get("sheet_name", ""): x for x in ktd_tum_sheetler_tara(file_path)}
            toplam_kuyruk = 0
            toplam_satir = 0
            rows = []
            for sn in sheet_names:
                try:
                    kuyruklar, parcalar, ktd_col_map = ktd_sistem_oku(file_path, sn)
                    kuyruk_sayisi_toplam = len(kuyruklar)
                    # Benzersiz kuyruk adları
                    benzersiz_kuyruk = len(set(kq.get("ad","") for kq in kuyruklar))
                    satir_sayisi = len(parcalar)
                    # Son sütun adı ve numarası
                    son_sutun = ""
                    if kuyruklar:
                        max_col = max(kq.get("seri_col", 0) for kq in kuyruklar)
                        # Sütun adını başlık satırından al
                        son_kq = next((kq for kq in kuyruklar if kq.get("seri_col") == max_col), None)
                        if son_kq:
                            son_sutun = f"{son_kq.get('ad','')}  (sütun {max_col+1})"
                except Exception:
                    kuyruk_sayisi_toplam = 0
                    benzersiz_kuyruk = 0
                    satir_sayisi = 0
                    son_sutun = ""
                toplam_kuyruk += kuyruk_sayisi_toplam
                toplam_satir += satir_sayisi
                item = tahminler.get(sn, {})
                rows.append((
                    sn,
                    item.get("tahmin_platform", ""),
                    item.get("tahmin_sistem", ""),
                    satir_sayisi,
                    benzersiz_kuyruk,
                    kuyruk_sayisi_toplam,
                    son_sutun,
                ))
            if target_tree is not None:
                for iid in target_tree.get_children():
                    target_tree.delete(iid)
                for vals in rows:
                    target_tree.insert("", "end", values=vals)
                self._refresh_ktd_preview_state(len(rows))
            if status_var is not None:
                preview_duration = time.perf_counter() - preview_started
                status_var.set(
                    f"{len(sheet_names)} sheet okundu. {toplam_satir} satır ürün ve {toplam_kuyruk} kuyruk numarası tespit edildi. "
                    f"Dosya: {format_bytes(os.path.getsize(file_path))} · Önizleme: {format_duration(preview_duration)}"
                )
        except Exception as e:
            if target_tree is not None:
                for iid in target_tree.get_children():
                    target_tree.delete(iid)
                self._refresh_ktd_preview_state(0)
            if status_var is not None:
                status_var.set(f"Önizleme hatası: {e}")

    def _bind_excel_drop_with_preview(self, widget, path_var, preview_tree=None, status_var=None):
        def _yukle(yol):
            yol = str(yol).strip().strip("{}")
            if yol:
                path_var.set(yol)
                self._ktd_drop_preview(
                    yol,
                    target_tree=preview_tree,
                    status_var=status_var
                )

        # ── Yöntem 1: tkinterdnd2 ────────────────────────────────
        if DND_FILES and hasattr(widget, "drop_target_register"):
            try:
                def _handle_drop(event):
                    _yukle(str(event.data))
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", _handle_drop)
                return
            except Exception:
                pass

        # ── Yöntem 2: Windows yerel DnD (ctypes) ─────────────────
        if _WIN_DND_AVAILABLE:
            wname = f"ktd_drop_{id(widget)}"
            _win_dnd_register_callback(wname, _yukle)

    # ════════════════════════════════════════════════════
    #  SAYFA 1 — Dosya Seçimi  (v3'ten korundu)
    # ════════════════════════════════════════════════════
    def _sayfa1(self):
        f, body = self._ui_page_shell(
            "Veri Yükleme",
            "İşlem yapmak istediğiniz KTD dosyalarını seçin ve çıktı dizinini belirleyerek veri işleme sürecini başlatın."
        )

        top_grid = tk.Frame(body, bg=S.APP_BG)
        top_grid.pack(fill="x", pady=(0, S.SPACE_3))
        top_grid.columnconfigure(0, weight=1)
        top_grid.columnconfigure(1, weight=1)

        ktd_card = self._ui_form_section(top_grid)
        ktd_card.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        ktd_inner = ktd_card.winfo_children()[0]
        icon_row = tk.Frame(ktd_inner, bg=S.SURFACE)
        icon_row.pack(fill="x", pady=(0, 10))
        tk.Label(icon_row, text="📄", bg="#EAF0FF", fg=S.ACC2, font=("Segoe UI Emoji", 11),
                 width=2, pady=6).pack(side="left")
        tk.Label(icon_row, text="KTD Dosyası", bg=S.SURFACE, fg=S.TXT_D,
                 font=("Segoe UI", 11, "bold")).pack(side="left", padx=(10, 0))
        ktd_row, ktd_entry = self._ui_field_row(
            ktd_inner, "Dosya Seçimi", self.v_ktd, button_text="Seç", button_cmd=self._ktd_sec, read_only=True
        )
        ktd_row.pack(fill="x")
        tk.Label(ktd_inner, text="Desteklenen formatlar: .KTD, .JSON, .CSV", bg=S.SURFACE,
                 fg=S.SUB_D, font=("Segoe UI", 7, "bold")).pack(anchor="w", pady=(8, 0))

        cikti_card = self._ui_form_section(top_grid)
        cikti_card.grid(row=0, column=1, sticky="nsew", padx=(10, 0))
        cikti_inner = cikti_card.winfo_children()[0]
        icon_row2 = tk.Frame(cikti_inner, bg=S.SURFACE)
        icon_row2.pack(fill="x", pady=(0, 10))
        tk.Label(icon_row2, text="🗂", bg="#FFF0E8", fg="#B86B2E", font=("Segoe UI Emoji", 11),
                 width=2, pady=6).pack(side="left")
        tk.Label(icon_row2, text="Çıktı Klasörü", bg=S.SURFACE, fg=S.TXT_D,
                 font=("Segoe UI", 11, "bold")).pack(side="left", padx=(10, 0))
        cikti_row, _cikti_entry = self._ui_field_row(
            cikti_inner, "Kayıt Dizini", self.v_cikti, button_text="Seç", button_cmd=self._cikti_sec, read_only=True
        )
        cikti_row.pack(fill="x")
        tk.Label(cikti_inner, text="Dosyaların kaydedileceği yerel veya bulut dizini", bg=S.SURFACE,
                 fg=S.SUB_D, font=("Segoe UI", 7, "bold")).pack(anchor="w", pady=(8, 0))

        # nav butonları önce (side=bottom)
        nav = tk.Frame(body, bg=S.APP_BG)
        nav.pack(side="bottom", fill="x", pady=(S.SPACE_3, 0))
        ttk.Button(nav, text="Tanımlamalar", style="GhostLight.TButton",
                   command=self._tanimlamalar_dialog).pack(side="left")
        ttk.Button(nav, text="Devam Et  →", style="PrimaryLight.TButton",
                   command=self._s1_ileri).pack(side="right")

        preview_shell, preview = self._ui_list_panel(body, "KTD Önizleme")
        preview_shell.pack(fill="both", expand=True, pady=(S.SPACE_3, 0))
        info = tk.Frame(preview, bg=S.SURFACE)
        info.pack(fill="x", pady=(0, 8))
        self.v_ktd_preview_status = tk.StringVar(value="Dosya seçtikten sonra tablo içeriği burada listelenecektir.")
        tk.Label(info, textvariable=self.v_ktd_preview_status, bg=S.SURFACE, fg=S.SUB_D, font=S.FS).pack(side="left")
        self.ktd_preview_count = self._ui_status_pill(info, "0 kayit bulundu", tone="default")
        self.ktd_preview_count.pack(side="right")

        table_host = tk.Frame(preview, bg=S.SURFACE)
        table_host.pack(fill="both", expand=True)
        cols = ("sheet", "platform", "sistem", "satir", "kuyruk_benzersiz", "kuyruk_toplam", "son_sutun")
        self.tv_ktd_preview = ttk.Treeview(table_host, columns=cols, show="headings", height=8)
        for col, label, width, anchor in (
            ("sheet",            "Sheet",             200, "w"),
            ("platform",         "Platform",          120, "w"),
            ("sistem",           "Sistem",            150, "w"),
            ("satir",            "Ürün Satırı",        90, "center"),
            ("kuyruk_benzersiz", "Benzersiz Kuyruk",   100, "center"),
            ("kuyruk_toplam",    "Toplam Kuyruk",      100, "center"),
            ("son_sutun",        "Son Sütun",          130, "w"),
        ):
            self.tv_ktd_preview.heading(col, text=label)
            self.tv_ktd_preview.column(col, width=width, anchor=anchor)
        self.tv_ktd_preview.pack(fill="both", expand=True)

        self.ktd_preview_empty = tk.Frame(table_host, bg=S.SURFACE)
        self.ktd_preview_empty.place(relx=0, rely=0, relwidth=1, relheight=1)
        tk.Label(self.ktd_preview_empty, text="◌", bg=S.SURFACE, fg="#CBD4E1",
                 font=("Segoe UI Symbol", 38)).pack(pady=(36, 6))
        tk.Label(self.ktd_preview_empty, text="Henüz Veri Yok", bg=S.SURFACE, fg=S.TXT_D,
                 font=("Segoe UI", 12, "bold")).pack()
        tk.Label(
            self.ktd_preview_empty,
            text="Dosya seçtikten sonra tablo içeriği burada listelenecektir. Lütfen yukarıdan geçerli bir KTD dosyası seçiniz.",
            bg=S.SURFACE, fg=S.SUB_D, font=("Segoe UI", 9), justify="center", wraplength=360
        ).pack(pady=(8, 0))
        self._refresh_ktd_preview_state(0)

        for drop_widget in (ktd_entry, ktd_inner, preview_shell, body, f):
            self._bind_excel_drop_with_preview(
                drop_widget, self.v_ktd,
                preview_tree=self.tv_ktd_preview,
                status_var=self.v_ktd_preview_status
            )

        # Görsel ipucu: sürükle-bırak destekleniyorsa önizleme alanına hint koy
        if DND_FILES or _WIN_DND_AVAILABLE:
            hint = tk.Label(
                self.ktd_preview_empty,
                text="veya KTD dosyasını buraya sürükleyin",
                bg=S.SURFACE, fg=S.ACC, font=("Segoe UI", 9, "bold"),
                cursor="hand2"
            )
            hint.pack(pady=(6, 0))
            # Hover renk değişimi
            def _on_enter(e):
                for w in (self.ktd_preview_empty, hint):
                    try: w.config(bg="#EEF4FF")
                    except Exception: pass
            def _on_leave(e):
                for w in (self.ktd_preview_empty, hint):
                    try: w.config(bg=S.SURFACE)
                    except Exception: pass
            for w in (self.ktd_preview_empty, hint):
                w.bind("<Enter>", _on_enter)
                w.bind("<Leave>", _on_leave)

        return f

    def _ktd_sec(self):
        y = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsm *.xlsx"), ("Tümü", "*.*")])
        if y:
            self.v_ktd.set(y)
            self._ktd_drop_preview(y, target_tree=getattr(self, "tv_ktd_preview", None), status_var=getattr(self, "v_ktd_preview_status", None))

    def _sablon_sec(self):
        y = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx"), ("Tümü", "*.*")])
        if y: self.v_sablon.set(y)

    def _cikti_sec(self):
        y = filedialog.askdirectory()
        if y: self.v_cikti.set(y)

    # [YENİ v4.1] Şablon snap yükleme ve önbellekleme
    def _snap_yukle(self, dosya_yolu):
        """
        Verilen dosya yolundan sablon_snapshot() okur.
        Aynı dosyayı tekrar okumamak için _snap_cache kullanır.
        """
        if dosya_yolu not in self._snap_cache:
            self._snap_cache[dosya_yolu] = sablon_snapshot(dosya_yolu)
        return self._snap_cache[dosya_yolu]

    def _perf_baslat(self):
        """Geçerli işlem için performans ölçüm oturumu başlatır."""
        self._perf = PerformanceRun(self.v_ktd.get(), self.v_cikti.get())
        return self._perf

    def _perf_al(self):
        """Var olan ölçüm oturumunu döndürür; yoksa güvenli şekilde oluşturur."""
        if self._perf is None:
            return self._perf_baslat()
        return self._perf

    def _perf_log_yaz(self, metin):
        """Performans satırlarını log paneline yazar; panel hazır değilse sessiz geçer."""
        if hasattr(self, "_log"):
            self._log_yaz(metin, "info")

    def _s1_ileri(self):
        # [YENİ v4.1] Şablon artık opsiyonel: KTD ve çıktı zorunlu
        eksik = [e for e, v in [
            ("KTD dosyası",   self.v_ktd.get()),
            ("Çıktı klasörü", self.v_cikti.get()),
        ] if not v]
        if eksik:
            messagebox.showwarning("Eksik", "Seçilmedi: " + ", ".join(eksik))
            return

        self.snap = None
        self.cfg.setdefault("son_ayarlar", {}).update({
            "ktd": self.v_ktd.get(),
            "cikti": self.v_cikti.get(),
        })
        cfg_kaydet(self.cfg)
        # KTD değiştiğinde seri analizi cache'ini sıfırla
        self._seri_analizi_cache.clear()
        self._preview_token += 1
        perf = self._perf_baslat()
        perf.record_event(
            "KTD dosyası seçildi",
            category="dosya",
            file_name=os.path.basename(self.v_ktd.get()),
            file_size_bytes=os.path.getsize(self.v_ktd.get()),
            file_size_human=format_bytes(os.path.getsize(self.v_ktd.get())),
        )

        # [YENİ v4] KTD sheetlerini tara, Sayfa 2 tablosunu doldur
        try:
            scan_started = time.perf_counter()
            self._sheet_tara_ve_doldur()
            perf.record_event(
                "KTD sheet tarama tamamlandı",
                category="analiz",
                duration_seconds=time.perf_counter() - scan_started,
                sheet_count=len(self._sheet_satirlari),
            )
        except Exception as e:
            messagebox.showerror("KTD Hatası", str(e))
            return

        self._sayfa_goster("2")

    # ════════════════════════════════════════════════════
    #  [YENİ v4] KTD TARAMA → Sayfa 2 veri hazırlama
    # ════════════════════════════════════════════════════
    def _sheet_tara_ve_doldur(self):
        """KTD dosyasini tarar. Platform/sistem tahmini ve KTD tiplerini config ile eslestirir."""
        sonuclar = ktd_tum_sheetler_tara(self.v_ktd.get())
        self._sheet_satirlari = []
        platformlar = self.cfg.get("platformlar", [])
        if not isinstance(platformlar, list):
            platformlar = []
        sistemler_map = self.cfg.get("sistemler", {})
        if not isinstance(sistemler_map, dict):
            sistemler_map = {}

        for s in sonuclar:
            # Platform: SADECE tam eşleşme (büyük/küçük harf farkı yok)
            # Eşleşme yoksa boş bırak — kullanıcı dropdown'dan seçsin
            tahmin_p = s["tahmin_platform"].strip().upper()
            nihai_plat = next(
                (p for p in platformlar if p.strip().upper() == tahmin_p),
                ""  # eşleşme yoksa boş
            )
            sis_listesi = sistemler_map.get(nihai_plat, []) if nihai_plat and isinstance(sistemler_map, dict) else []
            if not isinstance(sis_listesi, list):
                sis_listesi = []
            nihai_sis = _en_yakin_sistem(s["tahmin_sistem"], sis_listesi) if sis_listesi else s["tahmin_sistem"]

            # YP-YDT sistemi tespiti: sheet adında "_YP-YDT_" veya sonunda "_YP-YDT" varsa
            _sn_yp = s["sheet_name"]
            _is_yp_ydt = bool(re.search(r"_YP-YDT(?:_|$)", _sn_yp, re.IGNORECASE))
            self._sheet_satirlari.append({
                "sheet_name": _sn_yp,
                "c3_text": s["c3_text"],
                "tahmin_platform": s["tahmin_platform"],
                "tahmin_sistem": s["tahmin_sistem"],
                "v_dahil": tk.BooleanVar(value=True),
                "v_platform": tk.StringVar(value=nihai_plat),
                "v_sistem": tk.StringVar(value=nihai_sis),
                "v_ktd_tip": tk.StringVar(value="(Boş)"),
                "v_tip": tk.StringVar(value=""),
                "ktd_tip_options": list(s.get("ktd_tipleri") or []),
                "has_empty_ktd": s.get("has_empty_ktd", False),
                "is_yp_ydt": _is_yp_ydt,
            })
            if self._perf is not None:
                self._perf.record_sheet(
                    _sn_yp,
                    c3_text=s.get("c3_text", ""),
                    tahmin_platform=s.get("tahmin_platform", ""),
                    tahmin_sistem=s.get("tahmin_sistem", ""),
                    nihai_platform=nihai_plat,
                    nihai_sistem=nihai_sis,
                    ktd_tip_options=list(s.get("ktd_tipleri") or []),
                    has_empty_ktd=bool(s.get("has_empty_ktd", False)),
                )
        self._s2_tablo_yenile()

    # ════════════════════════════════════════════════════
    #  SAYFA 2 — [YENİ v4] Eşleştirme Tablosu
    # ════════════════════════════════════════════════════
    def _sayfa2(self):
        f, body = self._ui_page_shell(
            "Eşleştirme",
            "Sheet bazında platform, sistem, KTD tipi ve tip bilgisini kontrol edin."
        )

        topbar_shell = self._ui_form_section(body)
        topbar_shell.pack(fill="x", pady=(0, 10))
        topbar = topbar_shell.winfo_children()[0]
        tk.Label(topbar, text="Varsayılan Tip", bg=S.SURFACE, fg=S.SUB_D, font=S.LABEL_SM).pack(side="left")
        tk.Entry(topbar, textvariable=self.v_tip,
                 bg=S.ENT_L, fg=S.TXT_L, font=S.F, insertbackground=S.TXT_L,
                 relief="flat", bd=0, highlightthickness=1,
                 highlightbackground=S.BORDER, highlightcolor=S.ACC,
                 width=18).pack(side="left", padx=(8, 0), ipady=6)
        self._s2_count_lbl = tk.Label(topbar, text="", bg=S.SURFACE, fg=S.SUB_D, font=S.FS)
        self._s2_count_lbl.pack(side="right")
        self._ui_status_pill(topbar, "Sheet eşleme listesi", tone="default").pack(side="right", padx=(0, 8))

        # nav butonları ÖNCE (side=bottom — expand=True'dan önce pack edilmeli)
        nav = tk.Frame(body, bg=S.APP_BG)
        nav.pack(side="bottom", fill="x", pady=(S.SPACE_3, 0))
        ttk.Button(nav, text="← Geri", style="SecondaryLight.TButton",
                   command=lambda: self._sayfa_goster("1")).pack(side="left")
        ttk.Button(nav, text="Tümünü Seç", style="GhostLight.TButton",
                   command=self._s2_tumunu_sec).pack(side="left", padx=(8, 0))
        ttk.Button(nav, text="Tümünü Kaldır", style="GhostLight.TButton",
                   command=self._s2_tumunu_kaldir).pack(side="left", padx=(4, 0))
        ttk.Button(nav, text="İleri →", style="PrimaryLight.TButton",
                   command=self._s2_ileri).pack(side="right")

        list_shell = self._ui_form_section(body)
        list_shell.pack(fill="both", expand=True)
        list_card = list_shell.winfo_children()[0]

        info = tk.Frame(list_card, bg=S.SURFACE)
        info.pack(fill="x", pady=(0, 8))
        tk.Label(
            info,
            text="Her sheet için platform, sistem ve tip değerlerini doğrudan bu alandan güncelleyebilirsiniz.",
            bg=S.SURFACE, fg=S.SUB_D, font=S.FS
        ).pack(side="left")

        cvs_frame = tk.Frame(list_card, bg=S.SURFACE)
        cvs_frame.pack(fill="both", expand=True)
        sb = ttk.Scrollbar(cvs_frame)
        sb.pack(side="right", fill="y")
        self._s2_cvs = tk.Canvas(cvs_frame, bg=S.SURFACE, highlightthickness=0,
                                  yscrollcommand=sb.set)
        self._s2_cvs.pack(side="left", fill="both", expand=True)
        sb.config(command=self._s2_cvs.yview)
        self._s2_ic = tk.Frame(self._s2_cvs, bg=S.SURFACE)
        self._s2_win = self._s2_cvs.create_window((0, 0), window=self._s2_ic, anchor="nw")
        self._s2_ic.bind("<Configure>",
            lambda e: self._s2_cvs.configure(scrollregion=self._s2_cvs.bbox("all")))
        self._s2_cvs.bind("<Configure>",
            lambda e: self._s2_cvs.itemconfig(self._s2_win, width=e.width))
        self._s2_cvs.bind("<MouseWheel>",
            lambda e: self._s2_cvs.yview_scroll(-1*(e.delta//120), "units"))

        return f

    def _s2_baslik_ciz(self):
        pass   # artık _sayfa2 içinde inline

    def _s2_tablo_yenile(self):
        """Her sheet için sade kart-satır. C3 metni gizli tutulur."""
        for w in self._s2_ic.winfo_children():
            w.destroy()
        if hasattr(self, "_s2_count_lbl"):
            self._s2_count_lbl.config(text=f"{len(self._sheet_satirlari)} sheet")
        if not self._sheet_satirlari:
            self._ui_empty_state(self._s2_ic, "Gösterilecek sheet bulunamadı.").pack(fill="x")
            self._s2_ic.update_idletasks()
            self._s2_cvs.configure(scrollregion=self._s2_cvs.bbox("all"))
            return

        sistemler_map = self.cfg.get("sistemler", {}) if isinstance(self.cfg.get("sistemler", {}), dict) else {}

        for idx, sat in enumerate(self._sheet_satirlari):
            bg = S.SURFACE if idx % 2 == 0 else S.SURFACE_ALT
            row = tk.Frame(self._s2_ic, bg=bg, bd=1, relief="solid", highlightthickness=0, padx=12, pady=10)
            row.pack(fill="x", pady=(0, 8))

            ust = tk.Frame(row, bg=bg)
            ust.pack(fill="x", pady=(0, 8))
            tk.Checkbutton(ust, variable=sat["v_dahil"], bg=bg, activebackground=bg, selectcolor=S.BG2, bd=0).pack(side="left")
            tk.Label(ust, text=sat["sheet_name"], bg=bg, fg=S.TXT, font=("Segoe UI", 10, "bold"), anchor="w").pack(side="left", padx=(8, 8))
            ttk.Button(
                ust, text="⚡ Çakışma Analizi", style="GhostLight.TButton",
                command=lambda sn=sat["sheet_name"]: self._s2_seri_analizi_dialog(sn)
            ).pack(side="right", padx=(4, 0))
            ttk.Button(
                ust, text="🧠 Akıllı Analiz", style="GhostLight.TButton",
                command=lambda sn=sat["sheet_name"]: self._akilli_analiz_dialog(sn)
            ).pack(side="right", padx=(4, 0))
            ttk.Button(
                ust, text="🔍 Kuyrukları Gör", style="GhostLight.TButton",
                command=lambda sn=sat["sheet_name"]: self._s2_kuyruk_onizle(sn)
            ).pack(side="right")

            alanlar = tk.Frame(row, bg=bg)
            alanlar.pack(fill="x")
            for col in range(4):
                alanlar.columnconfigure(col, weight=1)

            plat_f = tk.Frame(alanlar, bg=bg)
            plat_f.grid(row=0, column=0, sticky="ew", padx=(0, 8))
            tk.Label(plat_f, text="Platform", bg=bg, fg=S.SUB, font=("Segoe UI", 7, "bold"), anchor="w").pack(anchor="w")
            plat_secenekler = list(self.cfg.get("platformlar", []) or [])
            e_plat = ttk.Combobox(plat_f, textvariable=sat["v_platform"],
                                   values=plat_secenekler,
                                   font=("Segoe UI", 10), state="normal")
            e_plat.pack(fill="x", ipady=3)

            sis_f = tk.Frame(alanlar, bg=bg)
            sis_f.grid(row=0, column=1, sticky="ew", padx=4)
            tk.Label(sis_f, text="Sistem", bg=bg, fg=S.SUB, font=("Segoe UI", 7, "bold"), anchor="w").pack(anchor="w")
            cb_sis = ttk.Combobox(sis_f, textvariable=sat["v_sistem"], values=[], font=("Segoe UI", 10), state="normal")
            cb_sis.pack(fill="x", ipady=4)

            ktd_tip_f = tk.Frame(alanlar, bg=bg)
            ktd_tip_f.grid(row=0, column=2, sticky="ew", padx=4)
            tk.Label(ktd_tip_f, text="KTD Tipi", bg=bg, fg=S.SUB, font=("Segoe UI", 7, "bold"), anchor="w").pack(anchor="w")
            _ktd_secenek = ["(Boş)"] + list(sat.get("ktd_tip_options") or [])
            cb_ktd_tip = ttk.Combobox(ktd_tip_f, textvariable=sat["v_ktd_tip"], values=_ktd_secenek, font=("Segoe UI", 10), state="readonly")
            cb_ktd_tip.pack(fill="x", ipady=4)

            tip_f = tk.Frame(alanlar, bg=bg)
            tip_f.grid(row=0, column=3, sticky="ew", padx=(8, 0))
            tk.Label(tip_f, text="Tip", bg=bg, fg=S.SUB, font=("Segoe UI", 7, "bold"), anchor="w").pack(anchor="w")
            cb_tip = ttk.Combobox(tip_f, textvariable=sat["v_tip"], values=[], font=("Segoe UI", 10), state="normal")
            cb_tip.pack(fill="x", ipady=4)

            def _refresh_row_options(*_, sat=sat, cb_sis=cb_sis, cb_tip=cb_tip):
                plat = sat["v_platform"].get().strip()
                sis_values = sistemler_map.get(plat, []) if isinstance(sistemler_map, dict) else []
                if not isinstance(sis_values, list):
                    sis_values = []
                cb_sis.configure(values=sis_values)
                tip_values = tip_listesi_getir(self.cfg, plat, sat["v_sistem"].get().strip())
                cb_tip.configure(values=tip_values)

            sat["v_platform"].trace_add("write", _refresh_row_options)
            sat["v_sistem"].trace_add("write", _refresh_row_options)
            _refresh_row_options()

        self._s2_ic.update_idletasks()
        self._s2_cvs.configure(scrollregion=self._s2_cvs.bbox("all"))

    def _s2_seri_analizi_dialog(self, sheet_name):
        """Çakışma Analizi: farklı kuyruklarda aynı parça+seri no'yu gösterir."""
        ktd_yolu = self.v_ktd.get()
        try:
            cakismalar = ktd_seri_analizi(ktd_yolu, sheet_name)
        except Exception as e:
            messagebox.showerror("Hata", str(e))
            return

        dlg = tk.Toplevel(self)
        dlg.title(f"Çakışma Analizi — {sheet_name}")
        dlg.geometry("700x480")
        dlg.minsize(540, 320)
        dlg.configure(bg=S.APP_BG)
        dlg.transient(self)
        dlg.grab_set()

        hdr = tk.Frame(dlg, bg="#7C2D12", padx=16, pady=12)
        hdr.pack(fill="x")
        tk.Label(hdr, text=f"⚡ Çakışma Analizi — {sheet_name}",
                 bg="#7C2D12", fg="white", font=("Segoe UI", 11, "bold")).pack(side="left")

        if not cakismalar:
            tk.Label(dlg, text="✓ Çakışma bulunamadı — farklı kuyruklarda aynı parça+seri no yok.",
                     bg=S.APP_BG, fg=S.OK, font=S.F).pack(padx=16, pady=20)
            ttk.Button(dlg, text="Kapat", style="SecondaryLight.TButton",
                       command=dlg.destroy).pack(anchor="e", padx=16, pady=8)
            return

        info = tk.Frame(dlg, bg="#FEF3C7", padx=14, pady=8)
        info.pack(fill="x")
        tk.Label(info,
                 text=f"⚠  {len(cakismalar)} çakışma bulundu.  "
                      "KKL üretilirken çakışan seri nolar otomatik  seriNo_kuyrukNo  formatına dönüşür.",
                 bg="#FEF3C7", fg="#92400E", font=S.FS, justify="left", wraplength=660).pack(anchor="w")

        tree_f = tk.Frame(dlg, bg=S.APP_BG)
        tree_f.pack(fill="both", expand=True, padx=12, pady=8)
        sb_y = ttk.Scrollbar(tree_f)
        sb_y.pack(side="right", fill="y")
        sb_x = ttk.Scrollbar(tree_f, orient="horizontal")
        sb_x.pack(side="bottom", fill="x")
        tree = ttk.Treeview(tree_f,
                            columns=("parca_no", "seri_no", "kuyruklar", "sonuc"),
                            show="headings",
                            yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.config(command=tree.yview)
        sb_x.config(command=tree.xview)
        tree.heading("parca_no",  text="Parça No")
        tree.heading("seri_no",   text="Seri No")
        tree.heading("kuyruklar", text="Çakışan Kuyruklar")
        tree.heading("sonuc",     text="Üretilecek Format")
        tree.column("parca_no",  width=120, anchor="w")
        tree.column("seri_no",   width=140, anchor="w")
        tree.column("kuyruklar", width=180, anchor="w")
        tree.column("sonuc",     width=220, anchor="w")
        tree.pack(fill="both", expand=True)
        tree.tag_configure("cakisma", background="#FDEAEA", foreground="#3E1414")

        for c in cakismalar:
            kuyruk_adlari = [kq2["kuyruk_ad"] for kq2 in c["kuyruklar"]]
            kuyruk_txt = ", ".join(kuyruk_adlari)
            ornek = f"{c['seri_no']}_{kuyruk_adlari[0]}"
            tree.insert("", "end",
                        values=(c["parca_no"], c["seri_no"], kuyruk_txt, ornek),
                        tags=("cakisma",))

        tk.Frame(dlg, bg=S.SEP, height=1).pack(fill="x", padx=12)
        ttk.Button(dlg, text="Kapat", style="SecondaryLight.TButton",
                   command=dlg.destroy).pack(anchor="e", padx=14, pady=8)

    def _s2_kuyruk_onizle(self, sheet_name):
        """Seçilen sheet'teki tüm kuyruk no, KTD tipi ve sütun sayısını gösterir."""
        try:
            _prof = profil_yukle(self.cfg, self.v_ktd.get(), sheet_name)
            _sa = dict((_prof or {}).get("satir_ayarlari") or DEFAULT_SATIR_AYARLARI)
            kuyruklar, _, _ = ktd_sistem_oku(
                self.v_ktd.get(), sheet_name,
                kuyruk_row=_sa.get("kuyruk_satiri", 6),
                baslik_row=_sa.get("baslik_satiri", 7),
                data_start_row=_sa.get("ilk_veri_satiri", 8),
                tip_row=_sa.get("ktd_tip_satiri", 4),
            )
        except Exception as e:
            messagebox.showerror("Hata", f"Sheet okunamadı:\n{e}")
            return

        dlg = tk.Toplevel(self)
        dlg.title(f"Kuyruklar — {sheet_name}")
        dlg.geometry("560x420")
        dlg.configure(bg=S.APP_BG)
        dlg.transient(self)
        dlg.grab_set()

        tk.Label(dlg, text=f"{sheet_name}  —  {len(kuyruklar)} kuyruk",
                 bg=S.APP_BG, fg=S.TXT, font=("Segoe UI", 11, "bold")
                 ).pack(anchor="w", padx=16, pady=(14, 6))

        frame = tk.Frame(dlg, bg=S.SURFACE, bd=1, relief="flat")
        frame.pack(fill="both", expand=True, padx=14, pady=(0, 10))

        sb = ttk.Scrollbar(frame)
        sb.pack(side="right", fill="y")
        tree = ttk.Treeview(frame, columns=("kuyruk", "ktd_tip", "sutun"), show="headings",
                            yscrollcommand=sb.set, selectmode="browse")
        sb.config(command=tree.yview)
        tree.heading("kuyruk",  text="Kuyruk No")
        tree.heading("ktd_tip", text="KTD Tipi")
        tree.heading("sutun",   text="Sütun Sayısı")
        tree.column("kuyruk",  width=220, anchor="w")
        tree.column("ktd_tip", width=160, anchor="center")
        tree.column("sutun",   width=110, anchor="center")
        tree.pack(fill="both", expand=True)
        tree.tag_configure("bos",  foreground=S.SUB)
        tree.tag_configure("dolu", foreground=S.TXT)

        for kq in kuyruklar:
            ktd = kq.get("ktd_tip", "") or ""
            sutun = kq.get("sutun_sayisi", 2)
            tree.insert("", "end",
                        values=(kq.get("ad", ""), ktd if ktd.strip() else "—", sutun),
                        tags=("bos" if not ktd.strip() else "dolu",))

        tk.Frame(dlg, bg=S.SEP, height=1).pack(fill="x", padx=14)
        ttk.Button(dlg, text="Kapat", style="SecondaryLight.TButton",
                   command=dlg.destroy).pack(anchor="e", padx=14, pady=8)

    # ════════════════════════════════════════════════════
    #  [YENİ] AKILLI ANALİZ MERKEZİ
    #  Büyük KTD Excel dosyalarını dondurmadan analiz eder.
    #  - Dialog anında açılır; arka plan thread + queue polling
    #  - openpyxl read_only sadece gerekli satırları okur
    #  - Dosya mtime+size ile cache; satır ayarı değişince temizlenir
    # ════════════════════════════════════════════════════
    # ════════════════════════════════════════════════════
    #  [v2] AKILLI ANALİZ MERKEZİ — Excel görünümü, kontrol listesi,
    #       kuyruk/REV/YP tespiti ve manuel kolon seçimi yeniden yazıldı.
    # ════════════════════════════════════════════════════
    def _akilli_analiz_dialog(self, sheet_name):
        """
        Akıllı Analiz Merkezi v2.
        - Excel view header = A, B, C... (gerçek Excel koordinatları)
        - Kontrol listesinde Sütun G/H... gibi harf gösterimi
        - Pending kolonlar Excel view'da ▲ ile işaretlenir
        - 4 durum: Kontrol bekliyor / Otomatik kabul et / Manuel kolon seç / Yok say
        - Manuel kolon seç → kullanıcı Excel view başlığına tıklar
        - Kontrol listesi satırına tıklayınca Excel view o bloğa gider
        """
        import queue as _queue
        import threading as _threading

        # ── Dropdown / status sabit tabloları ─────────────────────
        KARAR_SECENEKLER = [
            "Kontrol bekliyor",
            "Otomatik kabul et",
            "Manuel kolon seç",
            "Yok say",
        ]
        KARAR_TO_STATUS = {
            "Kontrol bekliyor":  STATUS_PENDING,
            "Otomatik kabul et": STATUS_AUTO_ACCEPTED,
            "Manuel kolon seç":  STATUS_MANUAL_SELECTED,
            "Yok say":           STATUS_IGNORED,
        }
        STATUS_TO_KARAR = {
            STATUS_PENDING:         "Kontrol bekliyor",
            STATUS_AUTO_ACCEPTED:   "Otomatik kabul et",
            STATUS_MANUAL_SELECTED: "Manuel kolon seç",
            STATUS_IGNORED:         "Yok say",
        }
        STATUS_SEMBOL = {
            STATUS_PENDING:         "⚠",
            STATUS_AUTO_ACCEPTED:   "✓",
            STATUS_MANUAL_SELECTED: "★",
            STATUS_IGNORED:         "—",
        }
        STATUS_HEADING_SFX = {
            STATUS_PENDING:         " ▲",
            STATUS_AUTO_ACCEPTED:   " ✓",
            STATUS_MANUAL_SELECTED: " ★",
            STATUS_IGNORED:         "",
        }
        STATUS_BG = {
            STATUS_PENDING:         "#FEF9C3",
            STATUS_AUTO_ACCEPTED:   "#DBEAFE",
            STATUS_MANUAL_SELECTED: "#D1FAE5",
            STATUS_IGNORED:         "#F3F4F6",
        }

        ktd_yolu = self.v_ktd.get()
        if not ktd_yolu or not os.path.isfile(ktd_yolu):
            messagebox.showerror("Hata", "Geçerli bir KTD dosyası seçili değil.", parent=self)
            return

        # ── Dialog durumu ──────────────────────────────────────────
        state = {
            "analiz":     None,
            "blok_no":    0,
            "satir_ayarlari": dict(DEFAULT_SATIR_AYARLARI),
            "ctrl_items": [],          # {col_idx, col_letter, baslik, gosterim, kind,
                                       #  status, sebep, karar_var(StringVar or None)}
            "manual_mode": {"active": False, "item_idx": None},
            "dlg_kapandi": False,
        }

        # Kayıtlı profili yükle
        profil = profil_yukle(self.cfg, ktd_yolu, sheet_name)
        if profil:
            state["satir_ayarlari"] = dict(
                profil.get("satir_ayarlari") or DEFAULT_SATIR_AYARLARI
            )
            state["blok_no"] = int(profil.get("blok_tercihi") or 0)
            # kolon_kararlari profil'den ctrl_items'a uygulama analiz sonrası yapılır

        ui_q = _queue.Queue()

        # ── Pencere ───────────────────────────────────────────────
        dlg = tk.Toplevel(self)
        dlg.title(f"Akıllı Analiz Merkezi — {sheet_name}")
        dlg.geometry("1260x800")
        dlg.minsize(960, 640)
        dlg.configure(bg=S.APP_BG)
        dlg.transient(self)

        # ── Üst başlık ────────────────────────────────────────────
        hdr = tk.Frame(dlg, bg=S.NAV_BG)
        hdr.pack(fill="x")
        tk.Label(hdr, text="🧠  Akıllı Analiz Merkezi",
                 bg=S.NAV_BG, fg="#FFFFFF",
                 font=("Segoe UI", 11, "bold")).pack(side="left", padx=16, pady=10)
        tk.Label(hdr, text=sheet_name, bg=S.NAV_BG, fg="#9EB0C8",
                 font=("Segoe UI", 10)).pack(side="left")
        loading_lbl = tk.Label(hdr, text="⟳  Analiz hazırlanıyor…",
                               bg=S.NAV_BG, fg="#7FC5F0", font=("Segoe UI", 9))
        loading_lbl.pack(side="right", padx=14)

        # ── Ana içerik ────────────────────────────────────────────
        icerik = tk.Frame(dlg, bg=S.APP_BG)
        icerik.pack(fill="both", expand=True)

        # Sol panel
        sol_outer = tk.Frame(icerik, bg=S.SURFACE, width=280, bd=1, relief="solid")
        sol_outer.pack(side="left", fill="y", padx=(10, 0), pady=10)
        sol_outer.pack_propagate(False)

        # Orta panel
        orta = tk.Frame(icerik, bg=S.APP_BG)
        orta.pack(side="left", fill="both", expand=True, padx=10, pady=10)

        # ── Alt buton çubuğu ─────────────────────────────────────
        alt_bar = tk.Frame(dlg, bg=S.SURFACE, bd=1, relief="solid")
        alt_bar.pack(side="bottom", fill="x")
        alt_inner = tk.Frame(alt_bar, bg=S.SURFACE)
        alt_inner.pack(fill="x", padx=14, pady=8)
        btn_test = ttk.Button(alt_inner, text="▶  Profil Test Et",
                              style="SecondaryLight.TButton", state="disabled")
        btn_test.pack(side="left")
        btn_profil_kaydet = ttk.Button(alt_inner, text="💾  Profili Kaydet",
                                       style="Accent.TButton", state="disabled")
        btn_profil_kaydet.pack(side="left", padx=(8, 0))
        ttk.Button(alt_inner, text="Kapat", style="Flat.TButton",
                   command=lambda: _on_kapat()).pack(side="right")

        # ════════════════════════════════════════════════════════
        #  SOL PANEL — özet + satır ayarları
        # ════════════════════════════════════════════════════════
        sol_sb = ttk.Scrollbar(sol_outer)
        sol_sb.pack(side="right", fill="y")
        sol_cvs = tk.Canvas(sol_outer, bg=S.SURFACE, highlightthickness=0,
                            yscrollcommand=sol_sb.set)
        sol_cvs.pack(side="left", fill="both", expand=True)
        sol_sb.config(command=sol_cvs.yview)
        sol_ic = tk.Frame(sol_cvs, bg=S.SURFACE)
        sol_win = sol_cvs.create_window((0, 0), window=sol_ic, anchor="nw")
        sol_ic.bind("<Configure>",
                    lambda e: sol_cvs.configure(scrollregion=sol_cvs.bbox("all")))
        sol_cvs.bind("<Configure>",
                     lambda e: sol_cvs.itemconfig(sol_win, width=e.width))
        sol_cvs.bind("<MouseWheel>",
                     lambda e: sol_cvs.yview_scroll(-1*(e.delta//120), "units"))

        ozet_f = tk.Frame(sol_ic, bg=S.SURFACE)
        ozet_f.pack(fill="x", padx=12, pady=(10, 0))
        tk.Label(ozet_f, text="DOSYA ANALİZİ", bg=S.SURFACE,
                 fg=S.SUB_D, font=S.EYEBROW).pack(anchor="w")
        ozet_lbl = tk.Label(ozet_f, text="Analiz bekleniyor…",
                            bg=S.SURFACE, fg=S.TXT_D, font=S.FS,
                            justify="left", wraplength=238, anchor="w")
        ozet_lbl.pack(anchor="w", pady=(4, 0))

        tk.Frame(sol_ic, bg=S.SEP, height=1).pack(fill="x", padx=8, pady=8)

        sa_f = tk.Frame(sol_ic, bg=S.SURFACE)
        sa_f.pack(fill="x", padx=12)
        tk.Label(sa_f, text="YAPISAL SATIR AYARLARI", bg=S.SURFACE,
                 fg=S.SUB_D, font=S.EYEBROW).pack(anchor="w")
        _sa_etiketler = [
            ("ktd_tip_satiri",  "KTD Tip Satırı"),
            ("kuyruk_satiri",   "Kuyruk Satırı"),
            ("baslik_satiri",   "Başlık Satırı"),
            ("ilk_veri_satiri", "İlk Veri Satırı"),
        ]
        sa_vars = {}
        for key, etiket in _sa_etiketler:
            r = tk.Frame(sa_f, bg=S.SURFACE)
            r.pack(fill="x", pady=(6, 0))
            tk.Label(r, text=etiket, bg=S.SURFACE, fg=S.TXT_D,
                     font=S.FS, anchor="w").pack(side="left", fill="x", expand=True)
            var = tk.StringVar(
                value=str(state["satir_ayarlari"].get(key, DEFAULT_SATIR_AYARLARI[key]))
            )
            sa_vars[key] = var
            tk.Entry(r, textvariable=var, width=5,
                     bg=S.ENT_L, fg=S.TXT_L, font=S.F,
                     relief="flat", bd=0, highlightthickness=1,
                     highlightbackground=S.BORDER,
                     highlightcolor=S.ACC).pack(side="right", ipady=4, ipadx=4)

        tk.Frame(sol_ic, bg=S.SEP, height=1).pack(fill="x", padx=8, pady=(10, 4))
        btn_sa_uygula = ttk.Button(sol_ic, text="↺  Satır Ayarını Uygula",
                                   style="GhostLight.TButton", state="disabled")
        btn_sa_uygula.pack(fill="x", padx=12, pady=(0, 6))
        tk.Frame(sol_ic, bg=S.SEP, height=1).pack(fill="x", padx=8, pady=(2, 6))
        oruntu_lbl = tk.Label(sol_ic, text="", bg=S.SURFACE, fg=S.SUB_D,
                              font=S.FS, justify="left", wraplength=238)
        oruntu_lbl.pack(anchor="w", padx=12, pady=(0, 10))

        # ════════════════════════════════════════════════════════
        #  ORTA PANEL — Manuel banner + Excel view + Kontrol listesi
        # ════════════════════════════════════════════════════════

        # Manuel seçim banner (başlangıçta gizli)
        manuel_banner = tk.Frame(orta, bg="#FEF3C7", bd=1, relief="solid")
        manuel_lbl = tk.Label(
            manuel_banner, text="",
            bg="#FEF3C7", fg="#92400E", font=S.FS,
            wraplength=700, justify="left"
        )
        manuel_lbl.pack(side="left", padx=10, pady=6)
        ttk.Button(
            manuel_banner, text="İptal", style="SecondaryLight.TButton",
            command=lambda: _manuel_iptal()
        ).pack(side="right", padx=10, pady=4)

        # Excel görünümü başlık + blok navigasyon
        excel_hdr = tk.Frame(orta, bg=S.APP_BG)
        excel_hdr.pack(fill="x")
        tk.Label(excel_hdr, text="Excel Görünümü",
                 bg=S.APP_BG, fg=S.TXT_D, font=S.SECTION_TITLE).pack(side="left")
        blok_nav_f = tk.Frame(excel_hdr, bg=S.APP_BG)
        blok_nav_f.pack(side="right")
        btn_onceki = ttk.Button(
            blok_nav_f, text="◀", style="GhostLight.TButton",
            state="disabled", width=3,
            command=lambda: _blok_git(state["blok_no"] - 1)
        )
        btn_onceki.pack(side="left")
        blok_lbl = tk.Label(blok_nav_f, text="Blok 1",
                            bg=S.APP_BG, fg=S.SUB_D, font=S.FS)
        blok_lbl.pack(side="left", padx=8)
        btn_sonraki = ttk.Button(
            blok_nav_f, text="▶", style="GhostLight.TButton",
            state="disabled", width=3,
            command=lambda: _blok_git(state["blok_no"] + 1)
        )
        btn_sonraki.pack(side="left")

        # Excel Treeview
        excel_wrap = tk.Frame(orta, bg=S.SURFACE, bd=1, relief="solid")
        excel_wrap.pack(fill="x", pady=(4, 0))
        excel_sb_y = ttk.Scrollbar(excel_wrap)
        excel_sb_y.pack(side="right", fill="y")
        excel_sb_x = ttk.Scrollbar(excel_wrap, orient="horizontal")
        excel_sb_x.pack(side="bottom", fill="x")
        excel_tree = ttk.Treeview(
            excel_wrap, show="headings", height=9,
            yscrollcommand=excel_sb_y.set, xscrollcommand=excel_sb_x.set
        )
        excel_sb_y.config(command=excel_tree.yview)
        excel_sb_x.config(command=excel_tree.xview)
        excel_tree.pack(fill="both", expand=True)
        excel_tree.tag_configure("indikator", background="#FEF9C3",
                                 foreground="#92400E", font=("Segoe UI", 8, "bold"))
        excel_tree.tag_configure("kuyruk",    background="#E8F0FE", foreground="#1A3A7A")
        excel_tree.tag_configure("baslik",    background="#F7FAFD", foreground=S.TXT_D)
        excel_tree.tag_configure("veri",      background=S.SURFACE, foreground=S.TXT)

        # Excel view renk açıklaması
        legend_f = tk.Frame(orta, bg=S.APP_BG)
        legend_f.pack(fill="x", pady=(2, 0))
        for leg_txt, leg_bg, leg_fg in [
            ("⚠ Kontrol bekliyor", "#FEF9C3", "#92400E"),
            ("✓ Otomatik kabul",    "#DBEAFE", "#1E40AF"),
            ("★ Manuel seçildi",   "#D1FAE5", "#065F46"),
            ("— Yok sayıldı",      "#F3F4F6", "#6B7280"),
        ]:
            lbl = tk.Label(legend_f, text=leg_txt, bg=leg_bg, fg=leg_fg,
                           font=("Segoe UI", 7, "bold"), padx=6, pady=2, relief="solid", bd=1)
            lbl.pack(side="left", padx=(0, 4))

        # Kontrol listesi
        tk.Frame(orta, bg=S.SEP, height=1).pack(fill="x", pady=(8, 0))
        kontrol_hdr = tk.Frame(orta, bg=S.APP_BG)
        kontrol_hdr.pack(fill="x", pady=(4, 0))
        tk.Label(kontrol_hdr, text="Kontrol Listesi",
                 bg=S.APP_BG, fg=S.TXT_D, font=S.SECTION_TITLE).pack(side="left")
        kontrol_sayisi_lbl = tk.Label(kontrol_hdr, text="",
                                      bg=S.APP_BG, fg=S.SUB_D, font=S.FS)
        kontrol_sayisi_lbl.pack(side="left", padx=(6, 0))
        tk.Label(kontrol_hdr,
                 text="Satıra tıklayarak o kolona gidin",
                 bg=S.APP_BG, fg=S.SUB_D, font=S.FS).pack(side="right")

        kontrol_wrap = tk.Frame(orta, bg=S.SURFACE, bd=1, relief="solid")
        kontrol_wrap.pack(fill="both", expand=True, pady=(4, 0))
        kontrol_sb_y = ttk.Scrollbar(kontrol_wrap)
        kontrol_sb_y.pack(side="right", fill="y")
        kontrol_cvs = tk.Canvas(kontrol_wrap, bg=S.SURFACE, highlightthickness=0,
                                yscrollcommand=kontrol_sb_y.set)
        kontrol_cvs.pack(fill="both", expand=True)
        kontrol_sb_y.config(command=kontrol_cvs.yview)
        kontrol_ic = tk.Frame(kontrol_cvs, bg=S.SURFACE)
        kontrol_win = kontrol_cvs.create_window((0, 0), window=kontrol_ic, anchor="nw")
        kontrol_ic.bind("<Configure>",
                        lambda e: kontrol_cvs.configure(scrollregion=kontrol_cvs.bbox("all")))
        kontrol_cvs.bind("<Configure>",
                         lambda e: kontrol_cvs.itemconfig(kontrol_win, width=e.width))
        kontrol_cvs.bind("<MouseWheel>",
                         lambda e: kontrol_cvs.yview_scroll(-1*(e.delta//120), "units"))

        # ════════════════════════════════════════════════════════
        #  İÇ YARDIMCI FONKSİYONLAR
        # ════════════════════════════════════════════════════════

        def _sa_oku():
            sa = {}
            for key, var in sa_vars.items():
                try:
                    sa[key] = int(var.get().strip())
                except (ValueError, TypeError):
                    sa[key] = DEFAULT_SATIR_AYARLARI[key]
            return sa

        def _ctrl_status_map():
            """0-indexed col_idx str → status"""
            return {str(it["col_idx"]): it["status"] for it in state["ctrl_items"]}

        def _blok_nav_guncelle(analiz, blok_no):
            max_c = analiz.get("max_column") or 0
            mb = max_blok_sayisi(max_c, BLOK_BOYUTU_VARSAYILAN)
            blok_lbl.config(text=f"Blok {blok_no + 1} / {mb + 1}")
            btn_onceki.config(state="normal" if blok_no > 0 else "disabled")
            btn_sonraki.config(state="normal" if blok_no < mb else "disabled")

        def _excel_gorunu_doldur(blok_no):
            """
            Excel treeview'ı:
              - Heading: A, B, C... + status sembolü (▲ ✓ ★)
              - Satır 1: indikator row (⚠ ✓ ★ — sembolleri, sarı bg)
              - Satır 2: kuyruk satırı değerleri
              - Satır 3: başlık satırı (farklıysa)
              - Sonraki: veri satırları
            Manuel mod aktifse heading metinlerine ◎ eklenir.
            """
            try:
                blok = blok_onizleme(
                    ktd_yolu, sheet_name,
                    blok_no=blok_no,
                    satir_ayarlari=state["satir_ayarlari"],
                    max_satirlar=22,
                )
                if blok.get("hata"):
                    return

                col_range   = blok.get("col_range", [])
                col_letters = blok.get("col_letters", [])
                hdr_sats    = blok.get("header_satirlari", {})
                veri_sats   = blok.get("veri_satirlari", [])
                sa_lokal    = state["satir_ayarlari"]

                if not col_range:
                    return

                col_ids = [str(c + 1) for c in col_range]
                smap    = _ctrl_status_map()
                is_man  = state["manual_mode"]["active"]

                excel_tree.configure(columns=col_ids)
                for i, (col_id, col_letter) in enumerate(zip(col_ids, col_letters)):
                    col_idx_0 = col_range[i]
                    status    = smap.get(str(col_idx_0), "")
                    sfx       = STATUS_HEADING_SFX.get(status, "")
                    man_hint  = "  ◎" if is_man else ""
                    heading   = col_letter + sfx + man_hint
                    excel_tree.heading(col_id, text=heading,
                                       command=lambda ci=col_idx_0, cl=col_letter:
                                           _heading_tiklandi(ci, cl))
                    excel_tree.column(col_id, width=88, minwidth=46, anchor="w")

                for iid in excel_tree.get_children():
                    excel_tree.delete(iid)

                # Indikator row
                ind = tuple(
                    STATUS_SEMBOL.get(smap.get(str(col_range[i]), ""), "")
                    for i in range(len(col_ids))
                )
                excel_tree.insert("", "end", values=ind, tags=("indikator",))

                # Kuyruk satırı
                kd = hdr_sats.get(sa_lokal["kuyruk_satiri"], [])
                if kd:
                    excel_tree.insert("", "end",
                                      values=tuple(_safe_text(v) for v in kd[:len(col_ids)]),
                                      tags=("kuyruk",))

                # Başlık satırı (farklıysa)
                if sa_lokal["baslik_satiri"] != sa_lokal["kuyruk_satiri"]:
                    bd = hdr_sats.get(sa_lokal["baslik_satiri"], [])
                    if bd:
                        excel_tree.insert("", "end",
                                          values=tuple(_safe_text(v) for v in bd[:len(col_ids)]),
                                          tags=("baslik",))

                # Veri satırları
                for row in veri_sats[:18]:
                    excel_tree.insert("", "end",
                                      values=tuple(_safe_text(v) for v in row[:len(col_ids)]),
                                      tags=("veri",))

            except Exception:
                pass

        def _heading_tiklandi(col_idx_0, col_letter):
            if state["manual_mode"]["active"]:
                _manuel_kolon_ata(col_idx_0, col_letter)

        def _manuel_kolon_ata(col_idx_0, col_letter):
            item_idx = state["manual_mode"]["item_idx"]
            if item_idx is None or item_idx >= len(state["ctrl_items"]):
                return
            item = state["ctrl_items"][item_idx]
            item["col_idx"]    = col_idx_0
            item["col_letter"] = col_letter
            item["status"]     = STATUS_MANUAL_SELECTED
            if item.get("karar_var"):
                item["karar_var"].set(STATUS_TO_KARAR[STATUS_MANUAL_SELECTED])
            state["manual_mode"]["active"]   = False
            state["manual_mode"]["item_idx"] = None
            _manuel_banner_gizle()
            _kontrol_listesi_doldur()
            _excel_gorunu_doldur(state["blok_no"])

        def _manuel_banner_goster(item_idx):
            item = state["ctrl_items"][item_idx]
            manuel_lbl.config(
                text=(
                    f"Manuel seçim aktif  —  \"{item['gosterim']}\" için "
                    f"Excel Görünümü'nde bir sütun başlığına (A, B, C…) tıklayın."
                )
            )
            manuel_banner.pack(fill="x", pady=(0, 6), before=excel_hdr)
            _excel_gorunu_doldur(state["blok_no"])

        def _manuel_banner_gizle():
            manuel_banner.pack_forget()
            _excel_gorunu_doldur(state["blok_no"])

        def _manuel_iptal():
            state["manual_mode"]["active"]   = False
            state["manual_mode"]["item_idx"] = None
            _manuel_banner_gizle()
            _kontrol_listesi_doldur()

        def _kontrol_listesi_doldur():
            for w in kontrol_ic.winfo_children():
                w.destroy()

            items = state["ctrl_items"]
            kontrol_sayisi_lbl.config(
                text=f"({len(items)} kolon)" if items else ""
            )

            if not items:
                tk.Label(kontrol_ic,
                         text="✔  Kontrol gerektiren kolon bulunamadı.",
                         bg=S.SURFACE, fg=S.OK, font=S.F).pack(padx=12, pady=14)
            else:
                for idx, item in enumerate(items):
                    status = item["status"]
                    bg     = STATUS_BG.get(status, S.SURFACE)

                    row_f = tk.Frame(kontrol_ic, bg=bg, cursor="hand2")
                    row_f.pack(fill="x")

                    def _tiklandi(_e, it=item):
                        _navigate_to_item(it)
                    row_f.bind("<Button-1>", _tiklandi)

                    info_f = tk.Frame(row_f, bg=bg)
                    info_f.pack(side="left", fill="x", expand=True, padx=(10, 0), pady=5)
                    info_f.bind("<Button-1>", _tiklandi)

                    sembol = STATUS_SEMBOL.get(status, "")
                    tk.Label(
                        info_f,
                        text=f"{sembol}  {item['gosterim']}",
                        bg=bg, fg=S.TXT_D,
                        font=("Segoe UI", 9, "bold"), anchor="w"
                    ).pack(anchor="w")
                    tk.Label(
                        info_f,
                        text=f"Sütun {item['col_letter']}  ·  {item['sebep']}",
                        bg=bg, fg=S.SUB_D, font=S.FS, anchor="w"
                    ).pack(anchor="w")

                    # Dropdown
                    karar_var = item.get("karar_var")
                    if karar_var is None:
                        karar_var = tk.StringVar()
                        item["karar_var"] = karar_var
                    karar_var.set(STATUS_TO_KARAR.get(status, "Kontrol bekliyor"))

                    cb = ttk.Combobox(
                        row_f, textvariable=karar_var,
                        values=KARAR_SECENEKLER,
                        state="readonly", width=20, font=S.FS
                    )
                    cb.pack(side="right", padx=(0, 10), pady=5)

                    def _karar_degisti(_e, it=item, kv=karar_var, _idx=idx):
                        secim = kv.get()
                        if secim == "Manuel kolon seç":
                            state["manual_mode"]["active"]   = True
                            state["manual_mode"]["item_idx"] = _idx
                            _manuel_banner_goster(_idx)
                        else:
                            yeni = KARAR_TO_STATUS.get(secim, STATUS_PENDING)
                            it["status"] = yeni
                            if (state["manual_mode"]["active"] and
                                    state["manual_mode"]["item_idx"] == _idx):
                                state["manual_mode"]["active"]   = False
                                state["manual_mode"]["item_idx"] = None
                                _manuel_banner_gizle()
                            _kontrol_listesi_doldur()
                            _excel_gorunu_doldur(state["blok_no"])

                    cb.bind("<<ComboboxSelected>>", _karar_degisti)

            kontrol_ic.update_idletasks()
            kontrol_cvs.configure(scrollregion=kontrol_cvs.bbox("all"))

        def _navigate_to_item(item):
            col_idx = item["col_idx"]
            hedef_blok = col_idx // BLOK_BOYUTU_VARSAYILAN
            if hedef_blok != state["blok_no"]:
                _blok_git(hedef_blok)
            else:
                _excel_gorunu_doldur(state["blok_no"])

        def _analiz_uygula(analiz):
            state["analiz"] = analiz
            if analiz.get("hata"):
                loading_lbl.config(text=f"⚠  {str(analiz['hata'])[:70]}", fg="#FFAA44")
                ozet_lbl.config(text=f"Hata: {analiz['hata']}")
                return

            loading_lbl.config(text="✔  Analiz tamamlandı", fg="#7FC5F0")

            kq_s   = len(analiz.get("kuyruklar", []))
            max_r  = analiz.get("max_row", 0)
            max_c  = analiz.get("max_column", 0)
            ctrl_s = len(analiz.get("kontrol_kolonlar", []))
            ozet_lbl.config(
                text=(
                    f"Satır: {max_r}  |  Sütun: {max_c}\n"
                    f"Kuyruk: {kq_s}\n"
                    f"Kontrol gerektiren: {ctrl_s} kolon"
                )
            )

            oruntu     = analiz.get("oruntu", "")
            ktd_tipler = analiz.get("ktd_tipler", [])
            oruntu_text = f"Desen: {oruntu}"
            if ktd_tipler:
                oruntu_text += "\nKTD: " + ", ".join(ktd_tipler[:5])
                if len(ktd_tipler) > 5:
                    oruntu_text += "…"
            oruntu_lbl.config(text=oruntu_text)

            # ctrl_items başlat
            saved_kk = {}
            if profil:
                saved_kk = profil.get("kolon_kararlari") or {}

            state["ctrl_items"] = []
            for kol in analiz.get("kontrol_kolonlar", []):
                saved_s = normalize_status(
                    saved_kk.get(str(kol["col_idx"]), STATUS_PENDING)
                )
                state["ctrl_items"].append({
                    "col_idx":    kol["col_idx"],
                    "col_letter": kol.get("col_letter", col_letter_of(kol["col_idx"])),
                    "baslik":     kol["baslik"],
                    "gosterim":   kol["gosterim"],
                    "kind":       kol.get("kind", "unknown"),
                    "status":     saved_s,
                    "sebep":      kol["sebep"],
                    "karar_var":  None,
                })

            _blok_nav_guncelle(analiz, state["blok_no"])
            _excel_gorunu_doldur(state["blok_no"])
            _kontrol_listesi_doldur()

            btn_test.config(state="normal")
            btn_profil_kaydet.config(state="normal")
            btn_sa_uygula.config(state="normal")

        def _blok_git(yeni):
            if state["analiz"] is None:
                return
            max_c = state["analiz"].get("max_column") or 0
            mb = max_blok_sayisi(max_c, BLOK_BOYUTU_VARSAYILAN)
            yeni = max(0, min(yeni, mb))
            if yeni == state["blok_no"] and state["analiz"]:
                _excel_gorunu_doldur(yeni)
                return
            state["blok_no"] = yeni
            if state["analiz"]:
                _blok_nav_guncelle(state["analiz"], yeni)
            _excel_gorunu_doldur(yeni)

        def _yeniden_analiz():
            sa = _sa_oku()
            state["satir_ayarlari"] = sa
            state["analiz"]         = None
            loading_lbl.config(text="⟳  Yeniden analiz yapılıyor…", fg="#7FC5F0")
            btn_test.config(state="disabled")
            btn_profil_kaydet.config(state="disabled")
            btn_sa_uygula.config(state="disabled")
            ozet_lbl.config(text="Analiz bekleniyor…")
            analiz_cache_temizle(ktd_yolu, sheet_name)

            def _worker():
                sonuc = hizli_on_analiz(ktd_yolu, sheet_name, sa)
                ui_q.put(("analiz_tamam", sonuc))
            _threading.Thread(target=_worker, daemon=True).start()

        btn_sa_uygula.config(command=_yeniden_analiz)

        def _profil_test():
            btn_test.config(state="disabled", text="⟳  Test çalışıyor…")
            sa = _sa_oku()
            kk = {str(it["col_idx"]): it["status"] for it in state["ctrl_items"]}

            def _worker():
                sonuc = profil_test_simule(ktd_yolu, sheet_name, sa, kk)
                ui_q.put(("test_tamam", sonuc))
            _threading.Thread(target=_worker, daemon=True).start()

        def _test_sonucu_goster(sonuc):
            btn_test.config(state="normal", text="▶  Profil Test Et")
            if not sonuc.get("success"):
                messagebox.showerror("Test Hatası",
                                     sonuc.get("hata", "Bilinmeyen hata"), parent=dlg)
                return
            riskler_txt = (
                "\n".join(f"⚠  {r}" for r in sonuc["riskler"])
                if sonuc["riskler"]
                else "✔  Kritik risk yok."
            )
            messagebox.showinfo(
                "Profil Test Sonucu",
                (
                    f"Kuyruk sayısı     :  {sonuc['kuyruk_sayisi']}\n"
                    f"Kontrol bekleyen  :  {sonuc['kontrol_onerilen']}\n"
                    f"Özel alan         :  {sonuc['ozel_alan_sayisi']}\n"
                    f"Desen             :  {sonuc['oruntu']}\n"
                    f"KTD Tipler        :  {', '.join(sonuc['ktd_tipler']) or '(yok)'}\n"
                    f"Toplam satır      :  {sonuc['max_row']}\n\n"
                    + riskler_txt
                ),
                parent=dlg
            )

        btn_test.config(command=_profil_test)

        def _profil_kaydet():
            sa = _sa_oku()
            state["satir_ayarlari"] = sa
            ktd_tipler_lst = []
            if state["analiz"]:
                ktd_tipler_lst = state["analiz"].get("ktd_tipler", [])

            # Pending olanlar var mı?
            pending_count = sum(
                1 for it in state["ctrl_items"] if it["status"] == STATUS_PENDING
            )
            if pending_count > 0:
                devam = messagebox.askyesno(
                    "Kontrol Bekleyen Kolon",
                    f"{pending_count} kolon hâlâ 'Kontrol bekliyor' durumunda.\n"
                    "Yine de kaydetmek istiyor musunuz?",
                    parent=dlg
                )
                if not devam:
                    return

            kk = {str(it["col_idx"]): it["status"] for it in state["ctrl_items"]}
            try:
                profil_kaydet_cfg(
                    self.cfg, ktd_yolu, sheet_name,
                    {
                        "satir_ayarlari":  sa,
                        "kolon_kararlari": kk,
                        "ktd_tipler":      ktd_tipler_lst,
                        "blok_tercihi":    state["blok_no"],
                    }
                )
                from config_store import cfg_oku as _cfg_oku
                self.cfg = _cfg_oku()
                if ktd_tipler_lst:
                    for sat in self._sheet_satirlari:
                        if sat.get("sheet_name") == sheet_name:
                            sat["v_ktd_tip"].set(ktd_tipler_lst[0])
                            break
                messagebox.showinfo(
                    "Profil Kaydedildi",
                    (
                        f"'{sheet_name}' profili kaydedildi.\n\n"
                        f"Satır: KTD={sa['ktd_tip_satiri']}  "
                        f"Kuyruk={sa['kuyruk_satiri']}  "
                        f"Başlık={sa['baslik_satiri']}  "
                        f"Veri={sa['ilk_veri_satiri']}\n"
                        f"Karar sayısı: {len(kk)}"
                    ),
                    parent=dlg
                )
            except Exception as exc:
                messagebox.showerror("Kayıt Hatası", str(exc), parent=dlg)

        btn_profil_kaydet.config(command=_profil_kaydet)

        # ── Queue polling ──────────────────────────────────────────
        def _poll():
            try:
                while True:
                    event, payload = ui_q.get_nowait()
                    if event == "analiz_tamam":
                        _analiz_uygula(payload)
                    elif event == "test_tamam":
                        _test_sonucu_goster(payload)
            except Exception:
                pass
            if not state["dlg_kapandi"]:
                dlg.after(100, _poll)

        def _on_kapat():
            state["dlg_kapandi"] = True
            dlg.destroy()

        dlg.protocol("WM_DELETE_WINDOW", _on_kapat)

        # ── Başlangıç analizi ──────────────────────────────────────
        def _baslangic_worker():
            sonuc = hizli_on_analiz(ktd_yolu, sheet_name, state["satir_ayarlari"])
            ui_q.put(("analiz_tamam", sonuc))

        _threading.Thread(target=_baslangic_worker, daemon=True).start()
        dlg.after(100, _poll)


    def _s2_tumunu_sec(self):
        for s in self._sheet_satirlari:
            s["v_dahil"].set(True)

    def _s2_tumunu_kaldir(self):
        for s in self._sheet_satirlari:
            s["v_dahil"].set(False)

    def _s2_ileri(self):
        secili = [s for s in self._sheet_satirlari if s["v_dahil"].get()]
        if not secili:
            messagebox.showwarning("Seçim Yok", "En az bir sheet seçin.")
            return

        for s in secili:
            if not s["v_platform"].get().strip():
                messagebox.showwarning("Eksik", f"'{s['sheet_name']}' için Platform adı boş.")
                return
            if not s["v_sistem"].get().strip():
                messagebox.showwarning("Eksik", f"'{s['sheet_name']}' için Sistem adı boş.")
                return
            tip_val = s.get("v_tip")
            if tip_val is None:
                s["v_tip"] = tk.StringVar(value=self.v_tip.get().strip())
                tip_val = s["v_tip"]
            if not tip_val.get().strip():
                global_tip = self.v_tip.get().strip()
                if global_tip:
                    tip_val.set(global_tip)
                else:
                    messagebox.showwarning("Eksik", f"'{s['sheet_name']}' için Tip girilmedi.")
                    return

        try:
            self._sistem_verileri = {}
            self._secili_sheets = []
            self._secili_sistemler = []
            eksik_sablon = []
            for s in secili:
                sheet_name = s["sheet_name"]
                nihai_plat = s["v_platform"].get().strip()
                nihai_sis = s["v_sistem"].get().strip()
                secili_ktd_tip_raw = s.get("v_ktd_tip", tk.StringVar(value="(Boş)")).get().strip()
                _prof = profil_yukle(self.cfg, self.v_ktd.get(), sheet_name)
                _sa = dict((_prof or {}).get("satir_ayarlari") or DEFAULT_SATIR_AYARLARI)
                sheet_load_started = time.perf_counter()
                kuyruklar, parcalar, ktd_col_map = ktd_sistem_oku(
                    self.v_ktd.get(), sheet_name,
                    kuyruk_row=_sa.get("kuyruk_satiri", 6),
                    baslik_row=_sa.get("baslik_satiri", 7),
                    data_start_row=_sa.get("ilk_veri_satiri", 8),
                    tip_row=_sa.get("ktd_tip_satiri", 4),
                )
                sheet_load_duration = time.perf_counter() - sheet_load_started
                perf = self._perf_al()
                perf.record_sheet(
                    sheet_name,
                    parse_duration_seconds=round(sheet_load_duration, 6),
                    parse_duration_human=format_duration(sheet_load_duration),
                    source_rows=len(parcalar),
                    detected_queue_count=len(kuyruklar),
                    detected_column_count=len(getattr(parcalar, "columns", [])),
                    mapped_header_count=len(ktd_col_map),
                    row_settings=dict(_sa),
                )
                # Filtreleme: konfig_tipi (kuyruk adından) VEYA ktd_tip (satır 3) eşleşmeli.
                # (Boş) → ikisi de boş olan kuyruklar
                if secili_ktd_tip_raw in ("(Boş)", ""):
                    kuyruklar = [kq for kq in kuyruklar
                                 if not str(kq.get("ktd_tip", "")).strip()
                                 and not str(kq.get("konfig_tipi", "")).strip()]
                    secili_ktd_tip = ""
                else:
                    kuyruklar = [kq for kq in kuyruklar if
                                 _safe_text(kq.get("konfig_tipi")) == secili_ktd_tip_raw
                                 or _safe_text(kq.get("ktd_tip")) == secili_ktd_tip_raw]
                    secili_ktd_tip = secili_ktd_tip_raw
                if not kuyruklar:
                    messagebox.showwarning("Kuyruk Bulunamadı", f"'{sheet_name}' için seçilen KTD Tipi altında kuyruk bulunamadı.")
                    return

                sheet_tip = s["v_tip"].get().strip()
                kayit = sablon_bul(self.cfg, nihai_plat, nihai_sis, sheet_tip)
                if kayit and os.path.isfile(kayit["dosya_yolu"]):
                    try:
                        ref_template = self._snap_yukle(kayit["dosya_yolu"])
                    except Exception as se:
                        ref_template = None
                        eksik_sablon.append(f"{nihai_plat}/{nihai_sis}/{sheet_tip}: {se}")
                else:
                    ref_template = None
                    if not kayit:
                        eksik_sablon.append(f"{nihai_plat}/{nihai_sis}/{sheet_tip}: kayıtlı şablon yok")
                    else:
                        eksik_sablon.append(f"{nihai_plat}/{nihai_sis}/{sheet_tip}: dosya bulunamadı → {kayit['dosya_yolu']}")

                self._secili_sheets.append({
                    "sheet_name": sheet_name,
                    "nihai_platform": nihai_plat,
                    "nihai_sistem": nihai_sis,
                    "nihai_tip": sheet_tip,
                    "ktd_tip": secili_ktd_tip,
                })
                self._secili_sistemler.append(sheet_name)
                # YP-YDT: sistem adına göre tespit (Yedek Parça veya Yer Destek Teçhizatı)
                _is_yp_ydt_sheet = nihai_sis in ("Yedek Parça", "Yer Destek Teçhizatı")
                self._sistem_verileri[sheet_name] = {
                    "kuyruklar": kuyruklar,
                    "parcalar": parcalar,
                    "ktd_col_map": ktd_col_map,
                    "nihai_platform": nihai_plat,
                    "nihai_sistem": nihai_sis,
                    "nihai_tip": sheet_tip,
                    "ktd_tip": secili_ktd_tip,
                    "ref_template": ref_template,
                    "miktar_modu": (kayit or {}).get("miktar_modu", "bagimli"),
                    "is_yp_ydt": _is_yp_ydt_sheet,
                    "sistem_turu": "YP_YDT" if _is_yp_ydt_sheet else None,
                }

            if eksik_sablon:
                messagebox.showerror(
                    "Eksik Şablon",
                    "Bazı sheetler için kayıtlı referans şablon bulunamadı\n\n" +
                    "\n".join(f"• {m}" for m in eksik_sablon)
                )
                return
        except Exception as e:
            messagebox.showerror("KTD Hatası", str(e))
            return

        self._kuyruk_listesi_doldur()
        self._sayfa_goster("3")
    # ════════════════════════════════════════════════════
    #  SAYFA 3 — Kuyruk Seçimi + Önizleme  (v3'ten, küçük güncellemeler)
    # ════════════════════════════════════════════════════
    def _sayfa3(self):
        f = ttk.Frame(self.sag)
        ttk.Label(f, text="Kuyruk Seçimi & Önizleme",
                  style="Title.TLabel").pack(anchor="w", pady=(0, 2))
        tk.Label(f, text="Oluşturulacak kuyrukları seçin. Satıra tıklayarak önizleme yapın.",
                 bg=S.BG, fg=S.SUB, font=S.FS).pack(anchor="w", pady=(0, 8))

        # nav butonları önce pack edilmeli (side=bottom)
        nav_s3 = ttk.Frame(f)
        nav_s3.pack(side="bottom", fill="x", pady=(10, 0))
        ttk.Button(nav_s3, text="← Geri", style="Flat.TButton",
                   command=lambda: self._sayfa_goster("2")).pack(side="left")
        ttk.Button(nav_s3, text="Oluştur  →", style="Success.TButton",
                   command=self._s3_ileri).pack(side="right")

        pw = tk.PanedWindow(f, orient="horizontal",
                             bg=S.SEP, sashwidth=5, sashrelief="flat")
        pw.pack(fill="both", expand=True)

        sol = tk.Frame(pw, bg=S.BG2)
        pw.add(sol, minsize=180)

        tk.Label(sol, text="KUYRUKLAR", bg=S.BG2,
                 fg=S.ACC, font=S.FB).pack(anchor="w", padx=10, pady=(10, 4))

        # Toplam kuyruk sayısı etiketi
        self._kuyruk_sayi_lbl = tk.Label(sol, text="", bg=S.BG2, fg=S.SUB, font=("Segoe UI", 8))
        self._kuyruk_sayi_lbl.pack(anchor="w", padx=10, pady=(0, 2))

        # ── Kuyruk arama kutusu ──
        self._v_kuyruk_ara = tk.StringVar()
        ara_hdr = tk.Label(sol, text="Kuyruk Ara", bg=S.BG2, fg=S.SUB, font=("Segoe UI", 8))
        ara_hdr.pack(anchor="w", padx=10, pady=(0, 2))
        ara_row = tk.Frame(sol, bg=S.BG2)
        ara_row.pack(fill="x", padx=10, pady=(0, 4))
        ara_entry = tk.Entry(
            ara_row, textvariable=self._v_kuyruk_ara,
            bg=S.ENT_L, fg=S.TXT_L, font=S.F, insertbackground=S.TXT_L,
            relief="flat", bd=0, highlightthickness=1,
            highlightbackground=S.BORDER, highlightcolor=S.ACC,
        )
        ara_entry.pack(side="left", fill="x", expand=True, ipady=5)
        ttk.Button(ara_row, text="Temizle", style="Flat.TButton",
                   command=lambda: self._v_kuyruk_ara.set("")).pack(side="left", padx=(4, 0))
        self._v_kuyruk_ara.trace_add("write", lambda *_: self._kuyruk_listesi_doldur())
        # ────────────────────────────────

        btn_f = tk.Frame(sol, bg=S.BG2)
        btn_f.pack(fill="x", padx=10, pady=(0, 6))
        ttk.Button(btn_f, text="Tümünü Seç", style="Flat.TButton",
                   command=self._tumunu_sec).pack(side="left", padx=(0, 4))
        ttk.Button(btn_f, text="Kaldır", style="Flat.TButton",
                   command=self._tumunu_kaldir).pack(side="left")

        cvs = tk.Canvas(sol, bg=S.BG2, highlightthickness=0)
        ksb = ttk.Scrollbar(sol, command=cvs.yview)
        cvs.configure(yscrollcommand=ksb.set)
        ksb.pack(side="right", fill="y")
        cvs.pack(fill="both", expand=True)
        self._kuyruk_ic = tk.Frame(cvs, bg=S.BG2)
        win = cvs.create_window((0, 0), window=self._kuyruk_ic, anchor="nw")
        self._kuyruk_ic.bind("<Configure>",
            lambda e: cvs.configure(scrollregion=cvs.bbox("all")))
        cvs.bind("<Configure>", lambda e: cvs.itemconfig(win, width=e.width))

        sag = tk.Frame(pw, bg=S.BG3)
        pw.add(sag, minsize=500)

        self._on_baslik = tk.Label(sag, text="⬅  Kuyruğa tıklayarak önizleme yapın",
                                    bg=S.BG3, fg=S.SUB, font=S.F)
        self._on_baslik.pack(anchor="w", padx=12, pady=(10, 6))

        summary_wrap = tk.Frame(sag, bg=S.BG3)
        summary_wrap.pack(fill="x", padx=12, pady=(0, 8))
        self._on_summary_cards = {}
        self._on_summary_card_frames = {}
        self._preview_filter_active = set()
        self._preview_all_items = {}   # item_id → set of error keys

        # Renk tanımları (filtre durumu için de kullanılır)
        self._summary_defs = [
            ("total",     "Toplam Satır",   "#31476B", S.TXT),
            ("dup",       "Seri Çakışması", "#C0392B", "white"),
            ("missing",   "Seri Boş",       "#FFF7CC", "#5C4A00"),
            ("unmatched", "KTD'de Yok",     "#FCE8D6", "#6A3A00"),
            ("extra",     "Şablonda Yok",   "#FFE4C4", "#5C3000"),
            ("qty",       "Miktar Uyumsuz", "#EEE8FF", "#46306B"),
            ("kuyruk_cakisma", "Kuyruk Çakışması", "#FDE68A", "#78350F"),
        ]
        for idx, (key, title, bgc, fgc) in enumerate(self._summary_defs):
            card = tk.Frame(summary_wrap, bg=bgc, padx=10, pady=6,
                            highlightthickness=2, highlightbackground=bgc)
            card.grid(row=0, column=idx, sticky="ew", padx=(0 if idx == 0 else 6, 0))
            summary_wrap.columnconfigure(idx, weight=1)
            lbl_title = tk.Label(card, text=title, bg=bgc, fg=fgc,
                     font=("Segoe UI", 8, "bold"))
            lbl_title.pack(anchor="w")
            value_lbl = tk.Label(card, text="0", bg=bgc, fg=fgc,
                                 font=("Segoe UI", 12, "bold"))
            value_lbl.pack(anchor="w")
            self._on_summary_cards[key] = value_lbl
            self._on_summary_card_frames[key] = (card, bgc, fgc)

            if key != "total":
                def _make_toggle(k=key):
                    def _toggle(e=None):
                        self._toggle_preview_filter(k)
                    return _toggle
                _tog = _make_toggle()
                for w in (card, lbl_title, value_lbl):
                    w.bind("<Button-1>", _tog)
                    w.configure(cursor="hand2")

        detail_card = tk.Frame(sag, bg="#20324E", padx=10, pady=8)
        detail_card.pack(fill="x", padx=12, pady=(0, 8))
        tk.Label(detail_card, text="Satır Detayı", bg="#20324E", fg=S.ACC, font=S.FB).pack(anchor="w")
        self._on_detay = tk.Label(detail_card,
                                  text="Bir satıra tıklayınca burada neden uyarı aldığı net görünür.",
                                  bg="#20324E", fg="#EAF1FB", font=S.FS,
                                  justify="left", anchor="w")
        self._on_detay.pack(fill="x", pady=(4, 0))

        tree_f = tk.Frame(sag, bg=S.BG3)
        tree_f.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        cols   = ("durum", "no", "en", "tr", "no_p", "miktar", "birim", "seri", "rev", "uyari")
        heads  = ("Durum", "No", "Parça Adı-EN", "Parça Adı-TR", "Parça No",
                  "Miktar", "Birim", "Fiziki Seri No", "Fiziki Revizyon", "Uyarı")
        widths = (108, 42, 160, 160, 95, 58, 58, 110, 80, 280)

        sb_y = ttk.Scrollbar(tree_f)
        sb_y.pack(side="right", fill="y")
        sb_x = ttk.Scrollbar(tree_f, orient="horizontal")
        sb_x.pack(side="bottom", fill="x")
        self._on_tree = ttk.Treeview(tree_f, columns=cols, show="headings",
                                      yscrollcommand=sb_y.set,
                                      xscrollcommand=sb_x.set)
        sb_y.config(command=self._on_tree.yview)
        sb_x.config(command=self._on_tree.xview)
        for col, head, w in zip(cols, heads, widths):
            self._on_tree.heading(col, text=head)
            self._on_tree.column(col, width=w, minwidth=40, anchor="center")
        for text_col in ("en", "tr", "uyari"):
            self._on_tree.column(text_col, anchor="w")
        self._on_tree.column("durum", anchor="center")
        self._on_tree.pack(fill="both", expand=True)

        self._on_tree.tag_configure("ok",             background="#1B2B42", foreground="#E3EAF4")
        self._on_tree.tag_configure("warn_missing",   background="#FFF7CC", foreground="#2A2410")
        self._on_tree.tag_configure("warn_dup",       background="#C0392B", foreground="white")
        self._on_tree.tag_configure("warn_unmatched", background="#FCE8D6", foreground="#4C2B14")
        self._on_tree.tag_configure("warn_qty",       background="#EEE8FF", foreground="#2E224A")
        self._on_tree.tag_configure("warn_extra",     background="#FFE4C4", foreground="#5C3000")
        # Çoklu hata kombinasyonları — iki rengin karışımı
        self._on_tree.tag_configure("warn_dup_extra",     background="#C0392B", foreground="white")
        self._on_tree.tag_configure("warn_dup_missing",   background="#C0392B", foreground="white")
        self._on_tree.tag_configure("warn_dup_unmatched", background="#C0392B", foreground="white")
        self._on_tree.tag_configure("warn_multi",         background="#F6D6D6", foreground="#3E1414")
        self._on_tree.tag_configure("warn_cakisma",       background="#FDE68A", foreground="#78350F")
        self._preview_row_meta = {}
        self._on_tree.bind("<<TreeviewSelect>>", self._on_preview_select)

        self._on_uyari = tk.Label(sag, text="", bg=S.BG3, fg=S.SUB, font=S.FS, justify="left", anchor="w")
        self._on_uyari.pack(fill="x", padx=12, pady=(0, 4))

        return f

    def _set_preview_summary(self, total=0, dup=0, missing=0, unmatched=0, qty=0, extra=0, kuyruk_cakisma=0):
        vals = {"total": total, "dup": dup, "missing": missing, "unmatched": unmatched, "qty": qty, "extra": extra, "kuyruk_cakisma": kuyruk_cakisma}
        for key, lbl in getattr(self, "_on_summary_cards", {}).items():
            lbl.config(text=str(vals.get(key, 0)))
        # Filtre aktifse highlight zaten _toggle_preview_filter'da yönetiliyor
        # Sadece sıfırlama sonrası filtre durumunu temizle
        if not any(vals.values()):
            self._preview_filter_active = set()
            self._update_card_highlights()

    def _update_card_highlights(self):
        """Aktif filtre kartlarını parlak kenarlıkla işaretle."""
        for key, (card, bgc, fgc) in getattr(self, "_on_summary_card_frames", {}).items():
            if key in self._preview_filter_active:
                card.configure(highlightbackground="#1A2A3A", highlightthickness=3)
            else:
                card.configure(highlightbackground=bgc, highlightthickness=2)

    def _toggle_preview_filter(self, key):
        """Kart filtresi aç/kapat."""
        if key in self._preview_filter_active:
            self._preview_filter_active.discard(key)
        else:
            self._preview_filter_active.add(key)
        self._update_card_highlights()
        self._apply_preview_filter()

    def _apply_preview_filter(self):
        """Aktif filtrelere göre tree satırlarını göster/gizle."""
        tree = self._on_tree
        active = self._preview_filter_active
        all_items = getattr(self, "_preview_all_items", {})

        # Önce hepsini geri ekle
        for item_id in list(tree.get_children()) + list(getattr(self, "_preview_detached", [])):
            try:
                tree.reattach(item_id, "", "end")
            except Exception:
                pass

        if not active:
            # Filtre yok — orijinal sırayı koru
            all_ids = list(all_items.keys())
            for i, item_id in enumerate(all_ids):
                try:
                    tree.move(item_id, "", i)
                except Exception:
                    pass
            self._preview_detached = []
            return

        # Filtrele: aktif filtrelerin HERHANGİ BİRİNE uyan satırları göster
        show = []
        hide = []
        for item_id, etypes in all_items.items():
            if etypes & active:
                show.append(item_id)
            else:
                hide.append(item_id)

        for item_id in hide:
            try:
                tree.detach(item_id)
            except Exception:
                pass
        self._preview_detached = hide

        for i, item_id in enumerate(show):
            try:
                tree.move(item_id, "", i)
            except Exception:
                pass

    def _on_preview_select(self, _event=None):
        sel = self._on_tree.selection()
        if not sel:
            self._on_detay.config(text="Bir satıra tıklayınca burada neden uyarı aldığı net görünür.", fg=S.SUB)
            return
        meta = self._preview_row_meta.get(sel[0], {})
        issues = meta.get("issues", [])
        if not issues:
            txt = (
                f"Durum: Temiz satır\n"
                f"Parça No: {meta.get('part_no','')}\n"
                f"Fiziki Seri No: {meta.get('seri','') or '—'}"
            )
            self._on_detay.config(text=txt, fg="#EAF1FB")
            return
        lines = [
            f"Parça No: {meta.get('part_no','')}",
            f"Fiziki Seri No: {meta.get('seri','') or '—'}",
            "Uyarılar:",
        ]
        for issue in issues:
            lines.append(f"• {issue}")
        self._on_detay.config(text="\n".join(lines), fg="#EAF1FB")
    def _kuyruk_listesi_doldur(self):
        for w in self._kuyruk_ic.winfo_children():
            w.destroy()
        # Mevcut seçim durumunu sakla — hem görünen hem gizli kuyruklara ait
        if not hasattr(self, "_tum_kuyruk_vars"):
            self._tum_kuyruk_vars = {}
        # kuyruk_vars'taki güncel değerleri ana depoya kaydet
        for key, var in self.kuyruk_vars.items():
            self._tum_kuyruk_vars[key] = var
        self.kuyruk_vars.clear()
        self._on_tree.delete(*self._on_tree.get_children())
        self._on_baslik.config(text="⬅  Kuyruğa tıklayarak önizleme yapın")

        ara = ""
        if hasattr(self, "_v_kuyruk_ara"):
            ara = _normalize_key(self._v_kuyruk_ara.get())

        for sheet_name in self._secili_sistemler:
            veri = self._sistem_verileri[sheet_name]
            nihai_sis = veri["nihai_sistem"]
            nihai_plat = veri["nihai_platform"]
            secili_ktd_tip = _safe_text(veri.get("ktd_tip"))

            eslesen = [kq for kq in veri["kuyruklar"] if not ara or ara in _normalize_key(kq["ad"])]
            if not eslesen:
                continue

            hdr_text = f"  ▸ {nihai_plat}  /  {nihai_sis}"
            if secili_ktd_tip:
                hdr_text += f"  [KTD Tipi: {secili_ktd_tip}]"
            hdr = tk.Label(self._kuyruk_ic, text=hdr_text, bg=S.BG3, fg=S.ACC, font=S.FB)
            hdr.pack(fill="x", padx=4, pady=(8, 2))

            for kq in eslesen:
                key = f"{sheet_name}::{kq['ad']}"
                _ref = veri.get("ref_template")
                sayi = (_ref or {}).get("toplam_fiziksel_satir", len(veri["parcalar"]))
                # Seçim durumunu koru — arama filtresi dışında kalsa bile
                if key in self._tum_kuyruk_vars:
                    var = self._tum_kuyruk_vars[key]
                else:
                    var = tk.BooleanVar(value=False)
                    self._tum_kuyruk_vars[key] = var
                self.kuyruk_vars[key] = var
                # Seçim değişince sayacı güncelle
                var.trace_add("write", lambda *_, sv=self: sv._kuyruk_sayac_guncelle())

                # 4 haneli belirsiz değer tespiti (sadece YP/YDT sistemleri)
                _has_tartismal = False
                if veri.get("is_yp_ydt"):
                    try:
                        _tart_check = _yp_ydt_tartismalı_bul(veri["parcalar"], kq["seri_col"])
                        _has_tartismal = bool(_tart_check)
                    except Exception:
                        _has_tartismal = False

                row = tk.Frame(self._kuyruk_ic, bg=S.BG2, cursor="hand2")
                row.pack(fill="x", padx=6, pady=2, ipady=5)

                tk.Checkbutton(row, variable=var, bg=S.BG2, fg=S.TXT, selectcolor=S.BG3, activebackground=S.BG2, bd=0).pack(side="left", padx=(8, 4))
                etiket = kq["ad"]
                if kq.get("ktd_tip"):
                    etiket += f"   ({kq['ktd_tip']})"
                tk.Label(row, text=etiket, bg=S.BG2, fg=S.TXT, font=S.FB).pack(side="left")

                bg_badge = S.ACC if sayi > 0 else S.SUB
                tk.Label(row, text=f" {sayi} ", bg=bg_badge, fg="white", font=("Segoe UI", 8, "bold"), padx=5, pady=1).pack(side="left", padx=8)

                # ⚠ Karar bekleyen badge (4 hane / daha önce karar verilmediyse)
                if _has_tartismal and key not in self._4hane_kararlar:
                    _warn_lbl = tk.Label(row, text=" ⚠ Karar Bekliyor ", bg="#B45309", fg="white",
                                         font=("Segoe UI", 8, "bold"), padx=4, pady=1)
                    _warn_lbl.pack(side="left", padx=4)
                    _warn_lbl.bind("<Button-1>", lambda e, sn=sheet_name, k=kq: self._onizle(sn, k))

                for w in [row] + list(row.winfo_children()):
                    if not isinstance(w, tk.Checkbutton):
                        w.bind("<Button-1>", lambda e, sn=sheet_name, k=kq: self._onizle(sn, k))

        if not self._kuyruk_ic.winfo_children() and ara:
            tk.Label(self._kuyruk_ic, text=f'"{self._v_kuyruk_ara.get()}" ile eşleşen kuyruk yok.', bg=S.BG2, fg=S.SUB, font=S.FS, wraplength=170).pack(padx=10, pady=16)

        # Toplam kuyruk sayısını güncelle
        if hasattr(self, "_kuyruk_sayi_lbl"):
            toplam = len(self.kuyruk_vars)
            secili = sum(1 for v in self.kuyruk_vars.values() if v.get())
            if ara:
                eslesen = sum(1 for k in self.kuyruk_vars if ara in _normalize_key(k.split("::", 1)[-1]))
                self._kuyruk_sayi_lbl.config(text=f"Bulunan: {eslesen} / Toplam: {toplam}  ·  Seçili: {secili}")
            else:
                self._kuyruk_sayi_lbl.config(text=f"Toplam: {toplam}  ·  Seçili: {secili}")

    def _yp_ydt_4hane_dialog(self, tartismalı_degerler, kuyruk_ad=""):
        """
        YP-YDT: 4 haneli belirsiz sayılar için kullanıcı karar diyalogu.
        Her değer için "Miktar" veya "Seri No" seçtirtir.
        Döner: {value_str: "adet"|"seri_no"} veya None (iptal/kapat)
        """
        if not tartismalı_degerler:
            return {}

        result = [None]
        dlg = tk.Toplevel(self)
        dlg.title("4 Haneli Değer — Tür Belirsiz")
        dlg.configure(bg=S.APP_BG)
        dlg.transient(self)
        dlg.grab_set()
        dlg.resizable(True, True)

        # Alt buton barı — sabit (önce pack et, alta yapışsın)
        btn_f = tk.Frame(dlg, bg=S.APP_BG, padx=16, pady=12)
        btn_f.pack(side="bottom", fill="x")
        tk.Frame(dlg, bg=S.SEP, height=1).pack(side="bottom", fill="x")

        def _tamam():
            result[0] = {v: vars_map[v].get() for v in vars_map}
            dlg.destroy()

        def _iptal():
            result[0] = None
            dlg.destroy()

        ttk.Button(btn_f, text="Tamam",
                   style="PrimaryLight.TButton",
                   command=_tamam).pack(side="right", padx=(8, 0))
        ttk.Button(btn_f, text="İptal",
                   style="SecondaryLight.TButton",
                   command=_iptal).pack(side="right")

        # Başlık
        hdr = tk.Frame(dlg, bg="#1D3A5E", padx=16, pady=12)
        hdr.pack(fill="x")
        tk.Label(hdr, text="⚠  4 Haneli Değer — Seri No mu, Miktar mı?",
                 bg="#1D3A5E", fg="white",
                 font=("Segoe UI", 11, "bold")).pack(side="left")

        # Bilgi
        info_f = tk.Frame(dlg, bg="#EEF4FF", padx=14, pady=10)
        info_f.pack(fill="x")
        bilgi_txt = (
            (f"Kuyruk: {kuyruk_ad}   |   " if kuyruk_ad else "") +
            "Aşağıdaki değerler 4 haneli sayı olduğundan otomatik tespit yapılamadı.\n"
            "Her biri için türünü seçin. Seçim bu önizleme/üretim için geçerlidir."
        )
        tk.Label(info_f, text=bilgi_txt, bg="#EEF4FF", fg="#1E3A5F",
                 font=S.FS, justify="left", wraplength=460).pack(anchor="w")

        # Kaydırılabilir içerik alanı
        scroll_outer = tk.Frame(dlg, bg=S.APP_BG)
        scroll_outer.pack(fill="both", expand=True, padx=16, pady=10)
        _sb = ttk.Scrollbar(scroll_outer)
        _sb.pack(side="right", fill="y")
        _canvas = tk.Canvas(scroll_outer, bg=S.APP_BG, bd=0, highlightthickness=0,
                             yscrollcommand=_sb.set)
        _canvas.pack(side="left", fill="both", expand=True)
        _sb.config(command=_canvas.yview)
        container = tk.Frame(_canvas, bg=S.APP_BG)
        _cwin = _canvas.create_window((0, 0), window=container, anchor="nw")

        def _on_configure(e):
            _canvas.configure(scrollregion=_canvas.bbox("all"))
            _canvas.itemconfig(_cwin, width=_canvas.winfo_width())
        container.bind("<Configure>", _on_configure)
        _canvas.bind("<Configure>", lambda e: _canvas.itemconfig(_cwin, width=e.width))

        vars_map = {}
        for val, count in sorted(tartismalı_degerler.items()):
            row_f = tk.Frame(container, bg=S.SURFACE, bd=1,
                             relief="solid", padx=12, pady=10)
            row_f.pack(fill="x", pady=(0, 8))

            tk.Label(row_f,
                     text=f'Değer:  "{val}"',
                     bg=S.SURFACE, fg=S.TXT,
                     font=("Segoe UI", 10, "bold")).pack(anchor="w")
            tk.Label(row_f,
                     text=f"({count} satırda geçiyor)",
                     bg=S.SURFACE, fg=S.SUB_D,
                     font=S.FS).pack(anchor="w")

            v = tk.StringVar(value="adet")   # varsayılan: Miktar
            vars_map[val] = v

            rb_f = tk.Frame(row_f, bg=S.SURFACE)
            rb_f.pack(anchor="w", pady=(6, 0))
            tk.Radiobutton(rb_f, text="Miktar (Adet)",
                           variable=v, value="adet",
                           bg=S.SURFACE, fg=S.TXT, font=S.F,
                           activebackground=S.SURFACE,
                           selectcolor=S.BG2).pack(side="left", padx=(0, 24))
            tk.Radiobutton(rb_f, text="Seri No",
                           variable=v, value="seri_no",
                           bg=S.SURFACE, fg=S.TXT, font=S.F,
                           activebackground=S.SURFACE,
                           selectcolor=S.BG2).pack(side="left")

        # Boyutu içeriğe göre ayarla (min 300, max 600px yükseklik)
        dlg.update_idletasks()
        h = min(600, max(300, 220 + len(tartismalı_degerler) * 110))
        dlg.geometry(f"500x{h}")

        dlg.protocol("WM_DELETE_WINDOW", _iptal)
        self.wait_window(dlg)
        return result[0]

    def _onizle(self, sheet_name, kq):
        # ── Token: önceki thread varsa sonucunu yoksay ──────────────
        self._preview_token += 1
        my_token = self._preview_token

        veri = self._sistem_verileri[sheet_name]
        nihai_sis   = veri["nihai_sistem"]
        nihai_tip_on = veri.get("nihai_tip", "")
        kq_ad = kq["ad"]

        # ── UI'yi hemen temizle / "yükleniyor" göster ───────────────
        self._on_baslik.config(text=f"⏳ Hesaplanıyor…  {nihai_sis} [{nihai_tip_on}]  ·  {kq_ad}")
        self._on_uyari.config(text="")
        self._on_tree.delete(*self._on_tree.get_children())
        self._preview_row_meta  = {}
        self._preview_all_items = {}
        self._preview_detached  = []
        self._preview_filter_active = set()
        self._update_card_highlights()
        self._set_preview_summary()
        self._on_detay.config(text="Bir satıra tıklayınca burada neden uyarı aldığı net görünür.", fg=S.SUB)

        ref_template = veri.get("ref_template")
        if not ref_template:
            self._on_baslik.config(text=f"⚠  {nihai_sis}  ·  {kq_ad}  — referans şablon bulunamadı")
            return

        # ── YP-YDT: 4 haneli belirsiz değerler için kullanıcıya sor (main thread) ──
        _tartismalı_kararlar_on = {}
        if veri.get("is_yp_ydt"):
            _key_tartis = f"{sheet_name}::{kq_ad}"
            # Daha önce karar verilmişse tekrar sorma
            if _key_tartis in self._4hane_kararlar:
                _tartismalı_kararlar_on = self._4hane_kararlar[_key_tartis]
            else:
                _tartismalı_on = _yp_ydt_tartismalı_bul(veri["parcalar"], kq["seri_col"])
                if _tartismalı_on:
                    _karar_on = self._yp_ydt_4hane_dialog(_tartismalı_on, kuyruk_ad=kq_ad)
                    if _karar_on is None:
                        self._on_baslik.config(
                            text=f"ℹ  {nihai_sis}  ·  {kq_ad}  — önizleme iptal edildi")
                        return
                    _tartismalı_kararlar_on = _karar_on
                    # Kararı sakla ve kuyruk listesini yenile (⚠ badge kalksın)
                    self._4hane_kararlar[_key_tartis] = _karar_on
                    self.after(0, self._s3_kuyruk_listele)

        # Ağır işi arka plan thread'inde yap; UI thread'i kilitleme
        # ── Şerit image helper — sadece main thread'de çağrılmalı ───
        if not hasattr(self, "_stripe_imgs"):
            self._stripe_imgs = {}

        def _get_stripe(c1, c2):
            key = (c1, c2)
            if key not in self._stripe_imgs:
                W, H, STRIPE = 16, 20, 3
                img = tk.PhotoImage(width=W, height=H)
                for y in range(H):
                    c = c1 if (y // STRIPE) % 2 == 0 else c2
                    img.put(c, to=(0, y, W, y + 1))
                self._stripe_imgs[key] = img
            return self._stripe_imgs[key]

        # ── Arka plan hesaplama ──────────────────────────────────────
        def _compute():
            # 1) Veri hazırla
            try:
                rows = _veri_hazirla_compat(
                    ref_template.get("parcalar", []),
                    veri["parcalar"], veri["ktd_col_map"],
                    kq["seri_col"], kq["rev_col"], cfg=self.cfg,
                    miktar_modu=veri.get("miktar_modu", "bagimli"),
                    sistem_turu=veri.get("sistem_turu", None),
                    tartismalı_kararlar=_tartismalı_kararlar_on,
                )
            except Exception as _e:
                if my_token == self._preview_token:
                    _err = str(_e)
                    self.after(0, lambda: (
                        self._on_baslik.config(
                            text=f"⚠  {nihai_sis}  ·  {kq_ad}  — önizleme hatası: {_err}"),
                        self._on_uyari.config(text=_err, fg=S.ERR),
                    ))
                return

            if my_token != self._preview_token:
                return  # başka bir önizleme talep edildi, çık

            # 2) Seri analizi — cache kullan (Excel'i tekrar okuma)
            cache_key = (self.v_ktd.get(), sheet_name)
            if cache_key not in self._seri_analizi_cache:
                try:
                    self._seri_analizi_cache[cache_key] = ktd_seri_analizi(
                        self.v_ktd.get(), sheet_name
                    )
                except Exception:
                    self._seri_analizi_cache[cache_key] = []
            _tum_cakismalar = self._seri_analizi_cache[cache_key]

            _cakisma_kuyruklar = {}
            for _c in _tum_cakismalar:
                _ck = (_normalize_key(_c["parca_no"]), _normalize_key(_c["seri_no"]))
                _cakisma_kuyruklar[_ck] = [_kq2["kuyruk_ad"] for _kq2 in _c["kuyruklar"]]

            if my_token != self._preview_token:
                return

            # 3) Hata setlerini hesapla
            seri_index = {}
            for idx, row in enumerate(rows):
                seri = _safe_text(row.get("Fiziki Seri No", ""))
                pno  = _normalize_key(_safe_text(row.get("Parça No", "")))
                if seri:
                    seri_index.setdefault((_normalize_key(seri), pno), []).append(idx)
            dup_rows = {i for vals in seri_index.values() if len(vals) > 1 for i in vals}

            unmatched_rows = set()
            missing_rows   = set()
            qty_rows       = set()
            extra_rows     = set()
            group_positions = {}
            for idx, row in enumerate(rows):
                if row.get("match_type") == "extra_physical":
                    extra_rows.add(idx)
                    continue
                part_uid = row.get("__part_uid")
                pos = group_positions.get(part_uid, 0)
                group_positions[part_uid] = pos + 1
                expected = int(row.get("__expected_qty", 0) or 0)
                matched  = int(row.get("__matched_count", 0) or 0)
                seri     = _safe_text(row.get("Fiziki Seri No", ""))
                qmode    = row.get("__quantity_mode", "bagimli")
                if qmode == "bagimsiz":
                    if not seri:
                        missing_rows.add(idx)
                    continue
                # YP-YDT: Adet=0 olan satırlar eksik (KTD'de bilgi girilmemiş)
                if qmode == "YP_YDT":
                    adet_yp = int(row.get("Adet", 0) or 0)
                    if adet_yp == 0:
                        missing_rows.add(idx)
                    continue
                if matched == 0:
                    unmatched_rows.add(idx)
                    continue
                if pos >= matched and matched < expected:
                    qty_rows.add(idx)
                    missing_rows.add(idx)
                    continue
                if not seri:
                    missing_rows.add(idx)

            kuyruk_cakisma_rows = set()
            for i2, row2 in enumerate(rows):
                _sn2 = _normalize_key(_safe_text(row2.get("Fiziki Seri No", "")))
                _pn2 = _normalize_key(_safe_text(row2.get("Parça No", "")))
                _ck2 = _cakisma_kuyruklar.get((_pn2, _sn2), [])
                if _ck2 and any(k != kq_ad for k in _ck2):
                    kuyruk_cakisma_rows.add(i2)

            if my_token != self._preview_token:
                return

            # 4) Her satır için görsel verileri hazırla (PhotoImage hariç)
            _ecode    = {"dup": "DUP", "extra": "ŞBL", "unmatched": "KTD",
                         "missing": "BOŞ", "qty": "MKT", "kuyruk_cakisma": "ÇKŞ"}
            _priority = ["dup", "unmatched", "extra", "qty", "missing", "kuyruk_cakisma"]
            _tag_map  = {"extra": "warn_extra", "dup": "warn_dup",
                         "unmatched": "warn_unmatched", "missing": "warn_missing",
                         "qty": "warn_qty", "kuyruk_cakisma": "warn_cakisma"}
            _color_map = {"dup": "#C0392B", "unmatched": "#FCE8D6", "extra": "#FFE4C4",
                          "missing": "#FFF7CC", "qty": "#EEE8FF", "kuyruk_cakisma": "#FDE68A"}

            row_data = []  # her eleman: (values_tuple, tag, stripe_colors_or_None, issues, meta)
            for i, row in enumerate(rows, 1):
                issues    = []
                idx       = i - 1
                expected  = int(row.get("__expected_qty", 0) or 0)
                matched   = int(row.get("__matched_count", 0) or 0)
                row_etypes = set()

                is_extra = idx in extra_rows
                if is_extra:
                    row_etypes.add("extra")
                    if idx in dup_rows:
                        row_etypes.add("dup")
                        issues.append("Aynı parça no ve seri no başka satırda da kullanılmış.")
                    issues.append(
                        f"KTD'de var ama şablonda tanımlı değil — Excel çıktısına yazılmayacak: "
                        f"{row.get('Parça No','')}"
                    )
                else:
                    if idx in dup_rows:
                        row_etypes.add("dup")
                        issues.append("Aynı parça no ve seri no başka satırda da kullanılmış.")
                    if idx in unmatched_rows:
                        row_etypes.add("unmatched")
                        issues.append("Şablondaki ürün için KTD'de uygun kayıt bulunamadı.")
                    else:
                        if idx in missing_rows:
                            row_etypes.add("missing")
                            _qm_r = rows[idx].get("__quantity_mode", "bagimli")
                            if _qm_r == "YP_YDT":
                                issues.append("KTD'de miktar/seri no girilmemiş (Adet=0).")
                            else:
                                issues.append("Fiziki seri no boş.")
                        if idx in qty_rows:
                            row_etypes.add("qty")
                            issues.append(f"Beklenen miktar {expected}, eksik kayıt {max(0, expected - matched)}.")

                _seri_n  = _normalize_key(_safe_text(row.get("Fiziki Seri No", "")))
                _pno_n   = _normalize_key(_safe_text(row.get("Parça No", "")))
                _cakisan = _cakisma_kuyruklar.get((_pno_n, _seri_n), [])
                if _cakisan:
                    _diger = [_k for _k in _cakisan if _k != kq_ad]
                    if _diger:
                        row_etypes.add("kuyruk_cakisma")
                        issues.append(f"Kuyruklar arası çakışma → {', '.join(_diger)}")

                if not issues:
                    status    = "✓ Temiz"
                    warn_text = "—"
                    tag       = "ok"
                    stripe_colors = None
                else:
                    ordered   = [e for e in _priority if e in row_etypes]
                    _full_warn = " | ".join(issues)
                    warn_text = _full_warn if len(_full_warn) <= 90 else _full_warn[:90] + "… [detay için tıkla]"
                    if len(row_etypes) == 1:
                        etype  = ordered[0]
                        tag    = _tag_map.get(etype, "warn_multi")
                        status = f"⚠ {_ecode[etype]}"
                        stripe_colors = None
                    else:
                        codes  = "+".join(_ecode.get(e, e) for e in ordered[:3])
                        status = f"⚠ {codes}"
                        tag    = "warn_dup" if "dup" in row_etypes else "warn_multi"
                        stripe_colors = (
                            _color_map.get(ordered[0], "#F6D6D6"),
                            _color_map.get(ordered[1], "#FFE4C4"),
                        )

                row_data.append((
                    (status, i,
                     row.get("Parça Adı-EN", ""), row.get("Parça Adı-TR", ""),
                     row.get("Parça No", ""),
                     row.get("Adet", ""), row.get("Birim", ""),
                     row.get("Fiziki Seri No", ""), row.get("Fiziki Revizyon", ""),
                     warn_text),
                    tag, stripe_colors, issues,
                    {"part_no": row.get("Parça No", ""),
                     "seri":    row.get("Fiziki Seri No", ""),
                     "error_types": row_etypes},
                    row_etypes,
                ))

            # 5) Özet sayıları ve mesajlar
            summary_vals = dict(
                total=len(rows), dup=len(dup_rows), missing=len(missing_rows),
                unmatched=len(unmatched_rows), qty=len(qty_rows),
                extra=len(extra_rows), kuyruk_cakisma=len(kuyruk_cakisma_rows),
            )
            msgs = []
            if dup_rows:          msgs.append(f"Seri no çakışması: {len(dup_rows)}")
            if missing_rows:      msgs.append(f"Seri no boş: {len(missing_rows)}")
            if unmatched_rows:    msgs.append(f"KTD'de bulunamayan: {len(unmatched_rows)}")
            if extra_rows:        msgs.append(f"Şablonda tanımsız: {len(extra_rows)}")
            if qty_rows:          msgs.append(f"Miktar uyumsuz: {len(qty_rows)}")
            if kuyruk_cakisma_rows: msgs.append(f"Kuyruk çakışması: {len(kuyruk_cakisma_rows)}")
            uyari_text = "   |   ".join(msgs) if msgs else "Önizleme temiz. Kritik uyarı bulunmadı."

            # 6) Sonuçları main thread'e gönder
            if my_token == self._preview_token:
                self.after(0, lambda: _update_ui(row_data, summary_vals, uyari_text))

        # ── UI güncelleme — main thread'de çalışır ──────────────────
        def _update_ui(row_data, summary_vals, uyari_text):
            if my_token != self._preview_token:
                return  # kullanıcı arada başka kuyruğa tıkladı
            self._on_baslik.config(
                text=f"Önizleme — {nihai_sis} [{nihai_tip_on}]  ·  {kq_ad}"
            )
            self._set_preview_summary(**summary_vals)
            self._preview_filter_active = set()
            self._preview_all_items     = {}
            self._preview_detached      = []
            self._update_card_highlights()

            # Tüm satırları tek seferde tree'e ekle
            tree = self._on_tree
            for (values, tag, stripe_colors, issues, meta, row_etypes) in row_data:
                stripe_img = _get_stripe(*stripe_colors) if stripe_colors else None
                item_id = tree.insert(
                    "", "end", values=values, tags=(tag,),
                    image=stripe_img or "",
                )
                self._preview_row_meta[item_id] = {**meta, "issues": issues}
                self._preview_all_items[item_id] = row_etypes

            self._on_uyari.config(text=uyari_text)

        threading.Thread(target=_compute, daemon=True).start()
    def _ktd_seri_analizi_dialog(self):
        """Tüm seçili sheet'lerdeki kuyrukları tarayıp seri no çakışmalarını gösterir."""
        ktd_yolu = getattr(self, "v_ktd", None)
        if ktd_yolu:
            ktd_yolu = ktd_yolu.get()
        if not ktd_yolu or not os.path.isfile(ktd_yolu):
            messagebox.showwarning("KTD Yok", "Önce KTD dosyası yükleyin.")
            return

        secili = getattr(self, "_secili_sheets", [])
        if not secili:
            messagebox.showwarning("Sheet Yok", "Önce eşleştirme adımını tamamlayın.")
            return

        dlg = tk.Toplevel(self)
        dlg.title("KTD Seri No Analizi")
        dlg.geometry("820x540")
        dlg.minsize(600, 400)
        dlg.configure(bg=S.APP_BG)
        dlg.transient(self)
        dlg.grab_set()

        # Başlık
        hdr = tk.Frame(dlg, bg=S.APP_BG)
        hdr.pack(fill="x", padx=16, pady=(14, 6))
        tk.Label(hdr, text="KTD Seri No Analizi", bg=S.APP_BG, fg=S.TXT,
                 font=("Segoe UI", 11, "bold")).pack(side="left")
        v_filtre = tk.StringVar()
        tk.Label(hdr, text="Parça No / Seri No ara:", bg=S.APP_BG, fg=S.SUB,
                 font=S.FS).pack(side="right", padx=(8, 4))
        ara_e = tk.Entry(hdr, textvariable=v_filtre, bg="white", fg=S.TXT,
                         font=S.F, relief="solid", bd=1, width=22)
        ara_e.pack(side="right")

        # Özet bar
        ozet_f = tk.Frame(dlg, bg=S.SURFACE, padx=12, pady=6)
        ozet_f.pack(fill="x", padx=12, pady=(0, 6))
        ozet_lbl = tk.Label(ozet_f, text="Taranıyor…", bg=S.SURFACE, fg=S.SUB, font=S.FS)
        ozet_lbl.pack(side="left")

        # Sheet seçici
        sheet_names = [s["sheet_name"] for s in secili]
        v_sheet = tk.StringVar(value=sheet_names[0] if sheet_names else "")
        if len(sheet_names) > 1:
            sheet_row = tk.Frame(dlg, bg=S.APP_BG)
            sheet_row.pack(fill="x", padx=12, pady=(0, 4))
            tk.Label(sheet_row, text="Sheet:", bg=S.APP_BG, fg=S.SUB, font=S.FS).pack(side="left")
            for sn in sheet_names:
                tk.Radiobutton(
                    sheet_row, text=sn, variable=v_sheet, value=sn,
                    bg=S.APP_BG, fg=S.TXT, font=S.FS, selectcolor=S.APP_BG,
                    command=lambda: _yukle()
                ).pack(side="left", padx=(6, 0))

        # Treeview
        tree_f = tk.Frame(dlg, bg=S.APP_BG)
        tree_f.pack(fill="both", expand=True, padx=12, pady=(0, 4))
        sb_y = ttk.Scrollbar(tree_f)
        sb_y.pack(side="right", fill="y")
        sb_x = ttk.Scrollbar(tree_f, orient="horizontal")
        sb_x.pack(side="bottom", fill="x")

        cols   = ("parca_no", "seri_no", "kuyruk_sayisi", "toplam_kayit", "kuyruk_listesi")
        heads  = ("Parça No", "Seri No", "Farklı Kuyruk", "Toplam Kayıt", "Kuyruklar (Satır No)")
        widths = (130, 160, 100, 100, 340)
        tree = ttk.Treeview(tree_f, columns=cols, show="headings",
                            yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        sb_y.config(command=tree.yview)
        sb_x.config(command=tree.xview)
        for col, head, w in zip(cols, heads, widths):
            tree.heading(col, text=head)
            tree.column(col, width=w, minwidth=60, anchor="w")
        tree.pack(fill="both", expand=True)

        tree.tag_configure("cakisma_farkli", background="#FDEAEA", foreground="#3E1414")
        tree.tag_configure("cakisma_ayni",   background="#FFF7CC", foreground="#5C4A00")

        # Kapat butonu
        tk.Frame(dlg, bg=S.SEP, height=1).pack(fill="x", padx=12)
        btn_row = tk.Frame(dlg, bg=S.APP_BG)
        btn_row.pack(fill="x", padx=12, pady=8)
        export_btn = ttk.Button(btn_row, text="Excel'e Aktar", style="Flat.TButton",
                                command=lambda: _export())
        export_btn.pack(side="left")
        ttk.Button(btn_row, text="Kapat", style="SecondaryLight.TButton",
                   command=dlg.destroy).pack(side="right")

        _tum_cakismalar = []

        def _yukle():
            sn = v_sheet.get()
            tree.delete(*tree.get_children())
            ozet_lbl.config(text="Taranıyor…")
            dlg.update_idletasks()
            try:
                cakismalar = ktd_seri_analizi(ktd_yolu, sn)
            except Exception as e:
                ozet_lbl.config(text=f"Hata: {e}", fg=S.ERR)
                return
            _tum_cakismalar.clear()
            _tum_cakismalar.extend(cakismalar)
            _filtrele()
            farkli_kuyruk = sum(1 for c in cakismalar if len(c["kuyruklar"]) > 1)
            ayni_kuyruk   = len(cakismalar) - farkli_kuyruk
            ozet_lbl.config(
                fg=S.ERR if cakismalar else S.OK,
                text=(
                    f"⚠ {len(cakismalar)} çakışma bulundu  "
                    f"({farkli_kuyruk} farklı kuyrukta,  {ayni_kuyruk} aynı kuyrukta)"
                    if cakismalar else "✓ Çakışma bulunamadı — tüm seri no'lar benzersiz."
                )
            )

        def _filtrele(*_):
            ara = _normalize_key(v_filtre.get())
            tree.delete(*tree.get_children())
            for c in _tum_cakismalar:
                pno = c["parca_no"]
                sno = c["seri_no"]
                if ara and ara not in _normalize_key(pno) and ara not in _normalize_key(sno):
                    continue
                kuyruk_txt = "  |  ".join(
                    f"{kq['kuyruk_ad']} (satır: {', '.join(str(s) for s in kq['satirlar'])})"
                    for kq in c["kuyruklar"]
                )
                farkli = len(c["kuyruklar"]) > 1
                tag = "cakisma_farkli" if farkli else "cakisma_ayni"
                tree.insert("", "end", values=(
                    pno, sno,
                    len(c["kuyruklar"]),
                    c["toplam"],
                    kuyruk_txt,
                ), tags=(tag,))

        def _export():
            if not _tum_cakismalar:
                messagebox.showinfo("Veri Yok", "Aktarılacak çakışma bulunamadı.", parent=dlg)
                return
            yol = filedialog.asksaveasfilename(
                parent=dlg, defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")],
                initialfile=f"KTD_Seri_Analizi_{v_sheet.get()}.xlsx"
            )
            if not yol:
                return
            try:
                from openpyxl import Workbook as _WB
                wb = _WB()
                ws = wb.active
                ws.title = "Seri Analizi"
                ws.append(["Parça No", "Seri No", "Farklı Kuyruk", "Toplam Kayıt", "Kuyruklar"])
                for c in _tum_cakismalar:
                    kuyruk_txt = " | ".join(
                        f"{kq['kuyruk_ad']} (satır:{','.join(str(s) for s in kq['satirlar'])})"
                        for kq in c["kuyruklar"]
                    )
                    ws.append([c["parca_no"], c["seri_no"],
                                len(c["kuyruklar"]), c["toplam"], kuyruk_txt])
                wb.save(yol)
                messagebox.showinfo("Kaydedildi", f"Dosya kaydedildi:\n{yol}", parent=dlg)
            except Exception as e:
                messagebox.showerror("Hata", str(e), parent=dlg)

        v_filtre.trace_add("write", _filtrele)
        _yukle()

    def _tumunu_sec(self):
        """Görünen (arama filtreli) kuyruklara seç uygular."""
        ara = _normalize_key(self._v_kuyruk_ara.get()) if hasattr(self, "_v_kuyruk_ara") else ""
        hedef = self._tum_kuyruk_vars if not ara else self.kuyruk_vars
        for key, var in hedef.items():
            if not ara or ara in _normalize_key(key.split("::", 1)[-1]):
                var.set(True)
        self._kuyruk_sayac_guncelle()

    def _tumunu_kaldir(self):
        """Görünen (arama filtreli) kuyruklardan seçimi kaldırır."""
        ara = _normalize_key(self._v_kuyruk_ara.get()) if hasattr(self, "_v_kuyruk_ara") else ""
        hedef = self._tum_kuyruk_vars if not ara else self.kuyruk_vars
        for key, var in hedef.items():
            if not ara or ara in _normalize_key(key.split("::", 1)[-1]):
                var.set(False)
        self._kuyruk_sayac_guncelle()

    def _s3_ileri(self):
        secili = []
        for sheet_name in self._secili_sistemler:
            for kq in self._sistem_verileri[sheet_name]["kuyruklar"]:
                key = f"{sheet_name}::{kq['ad']}"
                if self.kuyruk_vars.get(key, tk.BooleanVar()).get():
                    secili.append((sheet_name, kq))
        if not secili:
            messagebox.showwarning("Seçim Yok", "En az bir kuyruk seçin.")
            return

        # 4 haneli karar kontrolü — seçili kuyruklar için karar verilmemişse engelle
        karar_bekleyen = []
        for sheet_name, kq in secili:
            key = f"{sheet_name}::{kq['ad']}"
            veri = self._sistem_verileri[sheet_name]
            if not veri.get("is_yp_ydt"):
                continue
            if key in self._4hane_kararlar:
                continue  # karar zaten verilmiş
            try:
                _tart = _yp_ydt_tartismalı_bul(veri["parcalar"], kq["seri_col"])
                if _tart:
                    karar_bekleyen.append((sheet_name, kq, _tart))
            except Exception:
                pass

        if karar_bekleyen:
            mesaj = "Aşağıdaki kuyruklar için 4 haneli değer kararı verilmeden devam edilemez:\n\n"
            for sn, kq, _ in karar_bekleyen:
                mesaj += f"  • {sn}  /  {kq['ad']}\n"
            mesaj += "\nKuyruğa tıklayıp önizleme yaparak kararınızı verin, ardından tekrar deneyin."
            messagebox.showwarning("Karar Bekliyor", mesaj)
            return

        self._secili_kuyruklar = secili
        self._sayfa_goster("4")
        self.after(120, self._kkl_uret)

    # ════════════════════════════════════════════════════
    #  SAYFA 4 — Oluştur & Sonuç  (v3'ten korundu)
    # ════════════════════════════════════════════════════
    def _sayfa4(self):
        f = ttk.Frame(self.sag)
        self._s4_baslik = ttk.Label(f, text="KKL Dosyaları Oluşturuluyor…",
                                     style="Title.TLabel")
        self._s4_baslik.pack(anchor="w", pady=(0, 4))
        self._durum_lbl = tk.Label(f, text="Hazırlanıyor…",
                                    bg=S.BG, fg=S.SUB, font=S.FS)
        self._durum_lbl.pack(anchor="w", pady=(0, 8))
        self._progress = ttk.Progressbar(f, mode="determinate")
        self._progress.pack(fill="x", pady=(0, 12))

        log_card = tk.Frame(f, bg=S.BG2)
        log_card.pack(fill="both", expand=True)
        lsb = ttk.Scrollbar(log_card)
        lsb.pack(side="right", fill="y")
        self._log = tk.Text(log_card, bg=S.BG2, fg=S.TXT, font=S.FM,
                             bd=0, relief="flat", state="disabled",
                             wrap="word", yscrollcommand=lsb.set)
        lsb.config(command=self._log.yview)
        self._log.pack(fill="both", expand=True, padx=10, pady=8)
        self._log.tag_config("ok",   foreground=S.OK)
        self._log.tag_config("err",  foreground=S.ERR)
        self._log.tag_config("info", foreground=S.SUB)
        self._log.tag_config("head", foreground=S.ACC)

        # ── Alt butonlar ──────────────────────────────────
        nav = tk.Frame(f, bg=S.BG)
        nav.pack(fill="x", pady=(10, 0))

        self._btn_geri_s4 = ttk.Button(
            nav, text="← Geri", style="Flat.TButton",
            command=lambda: self._sayfa_goster("3"), state="disabled"
        )
        self._btn_geri_s4.pack(side="left")

        self._btn_yeni_islem = ttk.Button(
            nav, text="🏠 Yeni İşlem (Başa Dön)", style="Flat.TButton",
            command=self._yeni_islem, state="disabled"
        )
        self._btn_yeni_islem.pack(side="left", padx=(8, 0))

        self._btn_durdur = ttk.Button(
            nav, text="⏸ Durdur", style="Danger.TButton",
            command=self._uretimi_durdur, state="disabled"
        )
        self._btn_durdur.pack(side="left", padx=(8, 0))

        self._btn_devam = ttk.Button(
            nav, text="▶ Devam Et", style="Success.TButton",
            command=self._uretimi_devam_ettir, state="disabled"
        )
        self._btn_devam.pack(side="left", padx=(4, 0))

        self._btn_klasoru_ac = ttk.Button(
            nav, text="📂 Klasörü Aç", style="Accent.TButton",
            command=self._klasoru_ac, state="disabled"
        )
        self._btn_klasoru_ac.pack(side="right")

        return f

    def _log_yaz(self, metin, tag=""):
        self._log.configure(state="normal")
        self._log.insert("end", metin + "\n", tag)
        self._log.see("end")
        self._log.configure(state="disabled")
        self.update_idletasks()

    def _uretim_mesaji_gonder(self, tip, veri=None):
        try:
            self._uretim_queue.put((tip, veri))
        except Exception:
            pass


    def _kkl_uret(self):
        if self._uretim_running:
            return

        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")

        self._log_yaz("─" * 54, "info")
        tip_ozet = ", ".join(
            set(self._sistem_verileri[sn].get("nihai_tip", "?")
                for sn, _ in self._secili_kuyruklar))
        self._log_yaz(f"Tip(ler)  : {tip_ozet}", "head")
        klist = ", ".join(
            f"{self._sistem_verileri[sn]['nihai_sistem']}/{kq['ad']}"
            for sn, kq in self._secili_kuyruklar)
        self._log_yaz(f"Kuyruklar : {klist}", "head")
        perf = self._perf_al()
        perf.record_selection(
            sheet_count=len(set(sn for sn, _ in self._secili_kuyruklar)),
            queue_count=len(self._secili_kuyruklar),
            tip_summary=tip_ozet,
        )
        self._log_yaz(
            f"Performans: kaynak dosya {os.path.basename(self.v_ktd.get())} "
            f"({format_bytes(os.path.getsize(self.v_ktd.get()))})",
            "info"
        )
        self._log_yaz("─" * 54, "info")

        self._progress["maximum"] = max(1, len(self._secili_kuyruklar))
        self._progress["value"] = 0
        self._s4_baslik.config(text="KKL Dosyaları Oluşturuluyor…")
        self._durum_lbl.config(text="Arka planda üretiliyor… Arayüz kullanılabilir.")
        if hasattr(self, "_btn_yeni_islem"):
            self._btn_yeni_islem.config(state="disabled")
        if hasattr(self, "_btn_klasoru_ac"):
            self._btn_klasoru_ac.config(state="disabled")

        gorevler = []
        for sheet_name, kq in self._secili_kuyruklar:
            veri_sis = self._sistem_verileri[sheet_name]
            gorevler.append({
                "sheet_name": sheet_name,
                "kq": dict(kq),
                "nihai_plat": veri_sis["nihai_platform"],
                "nihai_sis": veri_sis["nihai_sistem"],
                "nihai_tip": veri_sis.get("nihai_tip", self.v_tip.get().strip()),
                "ref_template": veri_sis.get("ref_template"),
                "parcalar": veri_sis["parcalar"],
                "ktd_col_map": veri_sis["ktd_col_map"],
                "miktar_modu": veri_sis.get("miktar_modu", "bagimli"),
                "sistem_turu": veri_sis.get("sistem_turu", None),
                "cikti_klasoru": self.v_cikti.get(),
            })

        # ── YP-YDT: thread başlamadan ÖNCE 4 haneli belirsiz değerleri sor ──
        for gorev in gorevler:
            if gorev.get("sistem_turu") == "YP_YDT":
                kq_g = gorev["kq"]
                _key_g = f"{gorev['sheet_name']}::{kq_g.get('ad', '')}"
                # Daha önce karar verilmişse (önizlemeden) tekrar sorma
                if _key_g in self._4hane_kararlar:
                    gorev["tartismalı_kararlar"] = self._4hane_kararlar[_key_g]
                    continue
                _tart = _yp_ydt_tartismalı_bul(
                    gorev["parcalar"], kq_g["seri_col"]
                )
                if _tart:
                    _kararlar_g = self._yp_ydt_4hane_dialog(
                        _tart, kuyruk_ad=kq_g.get("ad", "")
                    )
                    if _kararlar_g is None:
                        # Kullanıcı iptal etti — üretimi başlatma
                        self._s4_baslik.config(text="Üretim iptal edildi.")
                        self._durum_lbl.config(text="4 haneli değer seçimi iptal edildi.")
                        if hasattr(self, "_btn_geri_s4"):
                            self._btn_geri_s4.config(state="normal")
                        return
                    gorev["tartismalı_kararlar"] = _kararlar_g
                    # Kararı sakla — aynı kuyruk için tekrar sorulmasın
                    self._4hane_kararlar[_key_g] = _kararlar_g
                else:
                    gorev["tartismalı_kararlar"] = {}
            else:
                gorev["tartismalı_kararlar"] = {}

        self._uretim_running = True
        self._uretim_durdur_flag = False
        self._uretim_devam_event.set()   # duraklatılmamış başlangıç durumu
        if hasattr(self, "_btn_durdur"):
            self._btn_durdur.config(state="normal")
        if hasattr(self, "_btn_devam"):
            self._btn_devam.config(state="disabled")
        if hasattr(self, "_btn_geri_s4"):
            self._btn_geri_s4.config(state="disabled")
        self._uretim_thread = threading.Thread(
            target=self._kkl_uret_worker,
            args=(gorevler,),
            daemon=True
        )
        self._uretim_thread.start()
        self.after(80, self._kkl_uret_poll)

    def _kkl_uret_worker(self, gorevler):
        basari = 0
        toplam = len(gorevler)
        for i, gorev in enumerate(gorevler):
            # ── Duraklat/Devam: event clear ise burada bekler ──────────
            self._uretim_devam_event.wait()

            # Durdurma (iptal) isteği kontrol et
            if self._uretim_durdur_flag:
                self._uretim_mesaji_gonder("log", ("info", "⏹  İşlem kullanıcı tarafından iptal edildi."))
                break

            nihai_plat = gorev["nihai_plat"]
            nihai_sis = gorev["nihai_sis"]
            nihai_tip = gorev["nihai_tip"]
            kq = gorev["kq"]
            ad = kq["ad"]

            dosya = (f"{nihai_plat}_{nihai_sis}_{ad}.xlsx".replace("/", "-").replace("\\", "-"))
            cikti_tam = os.path.join(gorev["cikti_klasoru"], dosya)
            self._uretim_mesaji_gonder("durum", f"Oluşturuluyor: {dosya}")

            try:
                toplam_started = time.perf_counter()
                ref_template = gorev["ref_template"]
                if not ref_template:
                    raise ValueError(
                        f"Referans şablon bulunamadı: {nihai_plat} / {nihai_sis} / {nihai_tip}"
                    )

                seri_started = time.perf_counter()
                try:
                    _cakismalar_g = ktd_seri_analizi(self.v_ktd.get(), gorev.get("sheet_name", ""))
                    _cakisma_map = {
                        (_normalize_key(c["parca_no"]), _normalize_key(c["seri_no"])): True
                        for c in _cakismalar_g
                    }
                except Exception:
                    _cakismalar_g = []
                    _cakisma_map = {}
                seri_duration = time.perf_counter() - seri_started

                # YP-YDT sistemlerde _seri_cozum_uygula (çakışma düzeltme) atlanır —
                # seri no yorumlaması zaten _veri_hazirla_yp_ydt içinde özel yapılır.
                cozum_started = time.perf_counter()
                _sistem_turu_gorev = gorev.get("sistem_turu", None)
                if _sistem_turu_gorev == "YP_YDT":
                    _parcalar_gorev = gorev["parcalar"]
                else:
                    _parcalar_gorev = _seri_cozum_uygula(
                        gorev["parcalar"], gorev["ktd_col_map"],
                        kq["seri_col"], kq["ad"], _cakisma_map
                    )
                cozum_duration = time.perf_counter() - cozum_started

                hazirla_started = time.perf_counter()
                veri = _veri_hazirla_compat(
                    ref_template.get("parcalar", []),
                    _parcalar_gorev,
                    gorev["ktd_col_map"],
                    kq["seri_col"], kq["rev_col"], cfg=self.cfg,
                    miktar_modu=gorev.get("miktar_modu", "bagimli"),
                    sistem_turu=_sistem_turu_gorev,
                    tartismalı_kararlar=gorev.get("tartismalı_kararlar", {}),
                )
                hazirla_duration = time.perf_counter() - hazirla_started

                # Üst başlık: platform | kuyruk no | sistem | tip, büyük harf
                baslik     = build_output_title(nihai_plat, ad, nihai_sis, nihai_tip)
                ust_baslik = build_output_ust_baslik(nihai_plat, nihai_sis, nihai_tip)
                yaz_started = time.perf_counter()
                sayi = kkl_olustur(cikti_tam, baslik, ad, veri, ust_baslik=ust_baslik)
                yaz_duration = time.perf_counter() - yaz_started
                toplam_duration = time.perf_counter() - toplam_started
                ist = uretim_istatistikleri(veri)

                perf = self._perf_al()
                perf.record_output(
                    sheet_name=gorev.get("sheet_name", ""),
                    queue_name=ad,
                    platform=nihai_plat,
                    system=nihai_sis,
                    tip=nihai_tip,
                    output_path=cikti_tam,
                    source_rows=len(gorev.get("parcalar", [])),
                    prepared_rows=len(veri),
                    physical_rows=sayi,
                    stats=dict(ist),
                    serial_analysis_duration_seconds=round(seri_duration, 6),
                    conflict_resolution_duration_seconds=round(cozum_duration, 6),
                    data_prepare_duration_seconds=round(hazirla_duration, 6),
                    workbook_write_duration_seconds=round(yaz_duration, 6),
                    total_duration_seconds=round(toplam_duration, 6),
                    total_duration_human=format_duration(toplam_duration),
                    detected_conflict_count=len(_cakismalar_g),
                )
                self._uretim_mesaji_gonder("log", ("ok", f"✔  {dosya}  ({sayi} fiziksel satır)"))
                self._uretim_mesaji_gonder(
                    "log",
                    ("info", f"    Seri dolu: {ist['seri_dolu']}/{ist['toplam']}  |  Rev dolu: {ist['rev_dolu']}/{ist['toplam']}  |  Ünite Yapısal Altı: {ist['unite_alti']}  |  Eşleşme zayıf/boş: {ist['eslesmeyen']}")
                )
                self._uretim_mesaji_gonder(
                    "log",
                    ("info", f"    Performans: hazırlama {format_duration(hazirla_duration)}  |  Excel yazma {format_duration(yaz_duration)}  |  toplam {format_duration(toplam_duration)}  |  çıktı {format_bytes(os.path.getsize(cikti_tam))}")
                )
                basari += 1
            except Exception as e:
                self._perf_al().record_event(
                    "KKL üretim hatası",
                    category="hata",
                    sheet_name=gorev.get("sheet_name", ""),
                    queue_name=ad,
                    output_file=dosya,
                    error=str(e),
                )
                self._uretim_mesaji_gonder("log", ("err", f"✘  {dosya}  →  {e}"))

            self._uretim_mesaji_gonder("progress", i + 1)

        self._uretim_mesaji_gonder("done", {
            "basari": basari,
            "toplam": toplam,
            "klasor": self.v_cikti.get(),
        })

    def _kuyruk_sayac_guncelle(self):
        if not hasattr(self, "_kuyruk_sayi_lbl"):
            return
        ara = _normalize_key(self._v_kuyruk_ara.get()) if hasattr(self, "_v_kuyruk_ara") else ""
        tum = getattr(self, "_tum_kuyruk_vars", self.kuyruk_vars)
        toplam = len(tum)
        secili = sum(1 for v in tum.values() if v.get())
        if ara:
            eslesen = sum(1 for k in tum if ara in _normalize_key(k.split("::", 1)[-1]))
            self._kuyruk_sayi_lbl.config(text=f"Bulunan: {eslesen} / Toplam: {toplam}  ·  Seçili: {secili}")
        else:
            self._kuyruk_sayi_lbl.config(text=f"Toplam: {toplam}  ·  Seçili: {secili}")

    def _uretimi_durdur(self):
        """Çalışan üretim işlemini duraklatır. Devam Et ile kaldığı yerden sürer."""
        if self._uretim_running and self._uretim_devam_event.is_set():
            self._uretim_devam_event.clear()   # worker bir sonraki görevde bekleyecek
            self._durum_lbl.config(text="⏸  Duraklatıldı — Devam Et'e basın.", fg=S.WARN)
            self._s4_baslik.config(text="⏸  Duraklatıldı")
            if hasattr(self, "_btn_durdur"):
                self._btn_durdur.config(state="disabled")
            if hasattr(self, "_btn_devam"):
                self._btn_devam.config(state="normal")

    def _uretimi_devam_ettir(self):
        """Duraklatılan üretim işlemini kaldığı yerden sürdürür."""
        if self._uretim_running and not self._uretim_devam_event.is_set():
            self._uretim_devam_event.set()     # worker devam eder
            self._durum_lbl.config(text="Arka planda üretiliyor… Arayüz kullanılabilir.", fg=S.SUB)
            self._s4_baslik.config(text="KKL Dosyaları Oluşturuluyor…")
            if hasattr(self, "_btn_devam"):
                self._btn_devam.config(state="disabled")
            if hasattr(self, "_btn_durdur"):
                self._btn_durdur.config(state="normal")

    def _kkl_uret_poll(self):
        try:
            while True:
                tip, veri = self._uretim_queue.get_nowait()
                if tip == "durum":
                    self._durum_lbl.config(text=veri)
                elif tip == "log":
                    tag, mesaj = veri
                    self._log_yaz(mesaj, tag)
                elif tip == "progress":
                    self._progress["value"] = veri
                elif tip == "done":
                    self._uretim_running = False
                    self._uretim_durdur_flag = False
                    self._uretim_devam_event.set()   # event'i sıfırla (olası pause temizle)
                    self._log_yaz("─" * 54, "info")
                    self._log_yaz(f"Tamamlandı: {veri['basari']}/{veri['toplam']} dosya.", "ok")
                    perf_report_path = ""
                    if self._perf is not None:
                        try:
                            for line in self._perf.summary_lines():
                                self._log_yaz(line, "info")
                            perf_report_path = self._perf.save_json(veri["klasor"])
                            self._log_yaz(f"Performans raporu: {perf_report_path}", "ok")
                        except Exception as pe:
                            self._log_yaz(f"Performans raporu yazılamadı: {pe}", "err")
                    self._log_yaz(f"Klasör: {veri['klasor']}", "info")
                    self._s4_baslik.config(text="✅  Tamamlandı")
                    self._durum_lbl.config(text=f"{veri['basari']}/{veri['toplam']} dosya oluşturuldu.", fg=S.SUB)
                    if hasattr(self, "_btn_durdur"):
                        self._btn_durdur.config(state="disabled")
                    if hasattr(self, "_btn_devam"):
                        self._btn_devam.config(state="disabled")
                    if hasattr(self, "_btn_geri_s4"):
                        self._btn_geri_s4.config(state="normal")
                    if hasattr(self, "_btn_yeni_islem"):
                        self._btn_yeni_islem.config(state="normal")
                    if hasattr(self, "_btn_klasoru_ac"):
                        self._btn_klasoru_ac.config(state="normal")
                    return
        except queue.Empty:
            pass

        if self._uretim_running:
            self.after(80, self._kkl_uret_poll)

    def _yeni_islem(self):
        """Form temizle, Sayfa 1'e dön."""
        self.v_ktd.set("")
        self.v_sablon.set("")
        self.v_cikti.set("")
        self.v_tip.set("")
        self._sheet_satirlari  = []
        self._secili_sheets    = []
        self._secili_sistemler = []
        self._secili_kuyruklar = []
        self._sistem_verileri  = {}
        self.snap         = None
        self.kuyruk_vars  = {}
        self._tum_kuyruk_vars = {}
        self._snap_cache  = {}
        self._sayfa_goster("1")

    # ════════════════════════════════════════════════════
    #  [v4] TANIMLAMALAR DİALOG — Platform & Sistem Yönetimi
    # ════════════════════════════════════════════════════


    def _tanimlamalar_dialog(self):
        """Platform, sistem ve şablon kayıtlarını yönetmek için sidebar+master-detail modal."""
        dlg = tk.Toplevel(self)
        dlg.title("Tanımlamalar")
        _sw = dlg.winfo_screenwidth()
        _sh = dlg.winfo_screenheight()
        _dw = min(1280, max(1000, int(_sw * 0.82)))
        _dh = min(820,  max(640,  int(_sh * 0.84)))
        dlg.geometry(f"{_dw}x{_dh}")
        dlg.minsize(960, 620)
        dlg.resizable(True, True)
        dlg.configure(bg=S.APP_BG if hasattr(S, "APP_BG") else S.BG)
        dlg.transient(self)
        dlg.grab_set()

        cfg_local = cfg_oku()
        BG   = S.APP_BG if hasattr(S, "APP_BG") else S.BG
        SRF  = S.SURFACE if hasattr(S, "SURFACE") else S.BG2
        BRDR = S.BORDER  if hasattr(S, "BORDER")  else "#D7E0EA"
        TXT  = S.TXT_D   if hasattr(S, "TXT_D")   else S.TXT
        SUB  = S.SUB_D   if hasattr(S, "SUB_D")   else S.SUB

        root = tk.Frame(dlg, bg=BG)
        root.pack(fill="both", expand=True)

        # ── Alt footer (önce pack → en alta yapışır) ─────────────────
        tk.Frame(root, bg=BRDR, height=1).pack(side="bottom", fill="x")
        footer = tk.Frame(root, bg=BG)
        footer.pack(side="bottom", fill="x", padx=16, pady=8)
        tk.Label(footer, text="Değişiklikler otomatik kaydedilir.",
                 bg=BG, fg=SUB, font=("Segoe UI", 8)).pack(side="left")
        ttk.Button(footer, text="Kapat", style="SecondaryLight.TButton",
                   command=dlg.destroy).pack(side="right")

        # ── Başlık satırı + pill sayaçlar ────────────────────────────
        hdr_bar = tk.Frame(root, bg=BG)
        hdr_bar.pack(fill="x", padx=16, pady=(12, 0))

        title_col = tk.Frame(hdr_bar, bg=BG)
        title_col.pack(side="left", fill="y")
        tk.Label(title_col, text="Tanımlamalar", bg=BG, fg=TXT,
                 font=("Segoe UI", 17, "bold")).pack(anchor="w")
        tk.Label(title_col, text="Platform · Sistem · Ürün · Şablon yönetimi",
                 bg=BG, fg=SUB, font=("Segoe UI", 8)).pack(anchor="w")

        pill_col = tk.Frame(hdr_bar, bg=BG)
        pill_col.pack(side="right", anchor="center")

        def _pill(parent, lbl, val, fg, pbg):
            f = tk.Frame(parent, bg=pbg, padx=8, pady=3)
            f.pack(side="left", padx=3)
            tk.Label(f, text=f"{val}  {lbl}", bg=pbg, fg=fg,
                     font=("Segoe UI", 8, "bold")).pack()

        plat_n  = len(cfg_local.get("platformlar", []))
        sis_n   = sum(len(v) for v in cfg_local.get("sistemler", {}).values()) if isinstance(cfg_local.get("sistemler", {}), dict) else 0
        urun_n  = len(cfg_local.get("urunler", []))
        sbl_n   = len(cfg_local.get("sablonlar", []))

        _pill_refs = {}
        for key, lbl, val, fg, pbg in [
            ("plat",  "Platform", plat_n, "#1858C8", "#E8F0FF"),
            ("sis",   "Sistem",   sis_n,  "#1C6B3A", "#E6F4EC"),
            ("urun",  "Ürün",     urun_n, "#9A5A00", "#FFF3E0"),
            ("sbl",   "Şablon",   sbl_n,  "#B91C1C", "#FDECEA"),
        ]:
            f = tk.Frame(pill_col, bg=pbg, padx=10, pady=4)
            f.pack(side="left", padx=3)
            lbl_w = tk.Label(f, text=f"{val}  {lbl}", bg=pbg, fg=fg,
                             font=("Segoe UI", 8, "bold"))
            lbl_w.pack()
            _pill_refs[key] = (lbl_w, fg, pbg, lbl)

        def _pills_guncelle():
            plat_n2 = len(self.cfg.get("platformlar", []))
            sis_n2  = sum(len(v) for v in self.cfg.get("sistemler", {}).values()) if isinstance(self.cfg.get("sistemler", {}), dict) else 0
            urun_n2 = len(self.cfg.get("urunler", []))
            sbl_n2  = len(self.cfg.get("sablonlar", []))
            for key, val2 in [("plat", plat_n2), ("sis", sis_n2), ("urun", urun_n2), ("sbl", sbl_n2)]:
                w, fg2, pbg2, lbl2 = _pill_refs[key]
                w.config(text=f"{val2}  {lbl2}")

        tk.Frame(root, bg=BRDR, height=1).pack(fill="x", padx=0, pady=(8, 0))

        # ── Ana gövde: sidebar + içerik ───────────────────────────────
        body = tk.Frame(root, bg=BG)
        body.pack(fill="both", expand=True)

        # ── Sidebar ──────────────────────────────────────────────────
        SB_BG     = "#111827"
        SB_ACTIVE = "#1F2D3D"
        SB_FG     = "#6B7A8D"
        SB_AFG    = "#E2E8F0"

        sidebar = tk.Frame(body, bg=SB_BG, width=72)
        sidebar.pack(side="left", fill="y")
        sidebar.pack_propagate(False)

        tk.Frame(sidebar, bg="#1E293B", height=1).pack(fill="x", pady=(10, 6))

        content_host = tk.Frame(body, bg=BG)
        content_host.pack(side="left", fill="both", expand=True)

        # ── Sekme panelleri ──────────────────────────────────────────
        tab_ps  = tk.Frame(content_host, bg=BG)
        tab_urn = tk.Frame(content_host, bg=BG)
        tab_ikm = tk.Frame(content_host, bg=BG)
        tab_sbl = tk.Frame(content_host, bg=BG)

        _aktif = {"frame": None, "btn": None}

        def _sidebar_icon_btn(parent, lines, aktif_bg, cmd):
            """İki satırlı sidebar ikon butonu."""
            f = tk.Frame(parent, bg=SB_BG, cursor="hand2")
            f.pack(fill="x", pady=1)
            lbl = tk.Label(f, text="\n".join(lines), bg=SB_BG, fg=SB_FG,
                           font=("Segoe UI", 8), justify="center",
                           padx=4, pady=10)
            lbl.pack(fill="x")
            def _enter(e): lbl.config(bg=SB_ACTIVE) if _aktif.get("btn") is not f else None
            def _leave(e): lbl.config(bg=SB_BG)     if _aktif.get("btn") is not f else None
            lbl.bind("<Enter>", _enter)
            lbl.bind("<Leave>", _leave)
            lbl.bind("<Button-1>", lambda e: cmd())
            f.bind("<Button-1>",   lambda e: cmd())
            return f, lbl

        def _switch_tab(frame, btn_frame, btn_lbl, aktif_bg):
            if _aktif["frame"]:
                _aktif["frame"].pack_forget()
            if _aktif["btn"]:
                _aktif["btn"][0].config(bg=SB_BG)
                _aktif["btn"][1].config(bg=SB_BG, fg=SB_FG)
            frame.pack(fill="both", expand=True)
            btn_frame.config(bg=aktif_bg)
            btn_lbl.config(bg=aktif_bg, fg=SB_AFG)
            _aktif["frame"] = frame
            _aktif["btn"]   = (btn_frame, btn_lbl)

        SB_DEFS = [
            (["◫", "P/S"],       tab_ps,  "#1D3557"),
            (["◉", "Ürün"],      tab_urn, "#92400E"),
            (["⊞", "Gruplar"],   tab_ikm, "#3B1F6B"),
            (["▣", "Şablon"],    tab_sbl, "#7F1D1D"),
        ]

        _sb_btns = []
        for lines, frame, aktif_bg in SB_DEFS:
            bf, bl = _sidebar_icon_btn(sidebar, lines, aktif_bg, cmd=lambda: None)
            _sb_btns.append((bf, bl, frame, aktif_bg))

        # Binding'leri doğru closure'la kur
        for bf, bl, frame, aktif_bg in _sb_btns:
            for w in (bf, bl):
                w.bind("<Button-1>", lambda e, f=frame, bff=bf, bll=bl, ab=aktif_bg:
                       _switch_tab(f, bff, bll, ab))

        tk.Frame(sidebar, bg="#1E293B", height=1).pack(fill="x", pady=4)

        # ── İlk sekmeyi aktif et ─────────────────────────────────────
        bf0, bl0, fr0, ab0 = _sb_btns[0]
        _switch_tab(fr0, bf0, bl0, ab0)

        # ══════════════════════════════════════════════════════════════
        # SEKME 1: Platform & Sistem — Sidebar master-detail
        # ══════════════════════════════════════════════════════════════

        # Dikey bölünme: sol master (platformlar) | sağ detail (sistemler tablosu)
        ps_body = tk.Frame(tab_ps, bg=BG)
        ps_body.pack(fill="both", expand=True)

        # Sol: Platform master listesi (200px sabit)
        ps_master = tk.Frame(ps_body, bg=SRF, width=280,
                              bd=0, highlightthickness=1,
                              highlightbackground=BRDR)
        ps_master.pack(side="left", fill="y")
        ps_master.pack_propagate(False)

        ps_mhdr = tk.Frame(ps_master, bg="#1A2E4A", padx=10, pady=8)
        ps_mhdr.pack(fill="x")
        tk.Label(ps_mhdr, text="PLATFORMLAR", bg="#1A2E4A", fg="white",
                 font=("Segoe UI", 8, "bold")).pack(side="left")
        p_count_lbl = tk.Label(ps_mhdr, text=str(plat_n),
                                bg="white", fg="#1A2E4A",
                                font=("Segoe UI", 8, "bold"), padx=6, pady=1)
        p_count_lbl.pack(side="right")

        # Platform arama + ekle
        p_add_wrap = tk.Frame(ps_master, bg=SRF, padx=8, pady=8)
        p_add_wrap.pack(fill="x")
        v_p_yeni = tk.StringVar()
        p_ent = tk.Entry(p_add_wrap, textvariable=v_p_yeni,
                         bg=S.ENT_L, fg=S.TXT_L, font=("Segoe UI", 9),
                         insertbackground=S.TXT_L, relief="flat", bd=0,
                         highlightthickness=1, highlightbackground=BRDR,
                         highlightcolor=S.ACC)
        p_ent.pack(side="left", fill="x", expand=True, ipady=5, ipadx=4)
        ttk.Button(p_add_wrap, text="+ Ekle", style="PrimaryLight.TButton",
                   command=lambda: _p_ekle()).pack(side="left", padx=(6, 0))

        tk.Frame(ps_master, bg=BRDR, height=1).pack(fill="x")

        p_lst_f = tk.Frame(ps_master, bg=SRF)
        p_lst_f.pack(fill="both", expand=True)
        p_sb = ttk.Scrollbar(p_lst_f)
        p_sb.pack(side="right", fill="y")
        p_lb = tk.Listbox(p_lst_f, bg=SRF, fg=S.TXT,
                           font=("Segoe UI", 10), selectbackground=S.ACC,
                           selectforeground="white", bd=0, highlightthickness=0,
                           activestyle="none", exportselection=False,
                           yscrollcommand=p_sb.set, cursor="hand2")
        p_lb.pack(fill="both", expand=True)
        p_sb.config(command=p_lb.yview)

        p_del_bar = tk.Frame(ps_master, bg="#FFF5F5", padx=8, pady=6)
        p_del_bar.pack(fill="x")
        ttk.Button(p_del_bar, text="Seçili Platformu Sil", style="Danger.TButton",
                   command=lambda: _p_sil()).pack(fill="x")

        # Sağ: Sistem detail paneli
        ps_detail = tk.Frame(ps_body, bg=BG)
        ps_detail.pack(side="left", fill="both", expand=True)

        # Detail üst başlık
        ps_dhdr = tk.Frame(ps_detail, bg=BG, padx=14, pady=10)
        ps_dhdr.pack(fill="x")
        ps_dhdr.columnconfigure(0, weight=1)
        ps_d_title = tk.Label(ps_dhdr, text="Bir platform seçin",
                               bg=BG, fg=TXT, font=("Segoe UI", 13, "bold"))
        ps_d_title.grid(row=0, column=0, sticky="w")
        ps_d_sub = tk.Label(ps_dhdr, text="Soldaki listeden platform seçerek sistemleri görün",
                             bg=BG, fg=SUB, font=("Segoe UI", 8))
        ps_d_sub.grid(row=1, column=0, sticky="w")
        ttk.Button(ps_dhdr, text="+ Sistem Ekle", style="PrimaryLight.TButton",
                   command=lambda: _s_dialog_ekle()).grid(row=0, column=1, rowspan=2, padx=(8,0), sticky="e")

        tk.Frame(ps_detail, bg=BRDR, height=1).pack(fill="x", padx=14)

        # Tablo başlık
        ps_tbl_hdr = tk.Frame(ps_detail, bg=S.BG3)
        ps_tbl_hdr.pack(fill="x", padx=14, pady=(6, 0))
        for txt, w, anchor in [("Sistem Adı", 0, "w"), ("Şablonlar", 100, "w"), ("Durum", 90, "w"), ("", 36, "w")]:
            lbl = tk.Label(ps_tbl_hdr, text=txt.upper(), bg=S.BG3, fg=SUB,
                           font=("Segoe UI", 7, "bold"), padx=6, pady=5,
                           width=w if w else 0, anchor=anchor)
            if w:
                lbl.pack(side="right")
            else:
                lbl.pack(side="left", fill="x", expand=True)
        tk.Frame(ps_detail, bg=BRDR, height=1).pack(fill="x", padx=14)

        ps_tbl_body = tk.Frame(ps_detail, bg=BG)
        ps_tbl_body.pack(fill="both", expand=True, padx=14, pady=(0, 4))
        ps_tbl_sb = ttk.Scrollbar(ps_tbl_body)
        ps_tbl_sb.pack(side="right", fill="y")
        ps_tbl_canvas = tk.Canvas(ps_tbl_body, bg=BG, highlightthickness=0,
                                   yscrollcommand=ps_tbl_sb.set)
        ps_tbl_canvas.pack(fill="both", expand=True)
        ps_tbl_sb.config(command=ps_tbl_canvas.yview)
        ps_tbl_inner = tk.Frame(ps_tbl_canvas, bg=BG)
        ps_tbl_cwin  = ps_tbl_canvas.create_window((0, 0), window=ps_tbl_inner, anchor="nw")
        ps_tbl_inner.bind("<Configure>", lambda e: (
            ps_tbl_canvas.configure(scrollregion=ps_tbl_canvas.bbox("all")),
            ps_tbl_canvas.itemconfig(ps_tbl_cwin, width=ps_tbl_canvas.winfo_width())
        ))
        ps_tbl_canvas.bind("<Configure>", lambda e: ps_tbl_canvas.itemconfig(ps_tbl_cwin, width=e.width))
        ps_tbl_canvas.bind("<MouseWheel>", lambda e: ps_tbl_canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        _secili_plat = {"v": None}

        def _sistem_tablosu_doldur():
            for w in ps_tbl_inner.winfo_children():
                w.destroy()
            plat = _secili_plat["v"]
            if not plat:
                tk.Label(ps_tbl_inner, text="Soldan bir platform seçin.",
                         bg=BG, fg=SUB, font=("Segoe UI", 9)).pack(anchor="w", padx=8, pady=12)
                return
            sistemler = self.cfg.get("sistemler", {}).get(plat, [])
            sablon_map = {}
            for sb in self.cfg.get("sablonlar", []):
                if sb.get("platform", "") == plat:
                    s = sb.get("sistem", "")
                    sablon_map[s] = sablon_map.get(s, 0) + 1
            if not sistemler:
                tk.Label(ps_tbl_inner, text="Bu platform için sistem yok. Sağ üstten ekleyin.",
                         bg=BG, fg=SUB, font=("Segoe UI", 9)).pack(anchor="w", padx=8, pady=12)
                return
            for i, sis in enumerate(sistemler):
                row_bg = SRF if i % 2 == 0 else BG
                rf = tk.Frame(ps_tbl_inner, bg=row_bg,
                               highlightthickness=1, highlightbackground=BRDR)
                rf.pack(fill="x", pady=1)
                tk.Label(rf, text=sis, bg=row_bg, fg=TXT,
                         font=("Segoe UI", 10, "bold"), padx=8, pady=7, anchor="w").pack(side="left", fill="x", expand=True)
                sbl_c = sablon_map.get(sis, 0)
                tk.Label(rf, text=f"{sbl_c} şablon" if sbl_c else "—",
                         bg=row_bg, fg=S.ACC if sbl_c else SUB,
                         font=("Segoe UI", 9), width=10, anchor="w").pack(side="right")
                status_bg = "#E6F4EC" if sbl_c else "#F3F4F6"
                status_fg = "#1C6B3A" if sbl_c else "#6B7280"
                status_txt = "Aktif" if sbl_c else "Boş"
                sk = tk.Label(rf, text=f"  {status_txt}  ", bg=status_bg, fg=status_fg,
                              font=("Segoe UI", 8, "bold"), pady=2)
                sk.pack(side="right", padx=6)
                del_btn = tk.Label(rf, text="✕", bg=row_bg, fg="#DC2626",
                                   font=("Segoe UI", 10, "bold"), padx=8, cursor="hand2")
                del_btn.pack(side="right")
                del_btn.bind("<Button-1>", lambda e, s=sis: _s_sil_by_name(s))
                rf.bind("<Enter>", lambda e, r=rf, orig=row_bg: r.config(bg=S.ACC2) if False else None)

        def _p_listele():
            p_lb.delete(0, "end")
            for p in self.cfg.get("platformlar", []):
                p_lb.insert("end", f"  {p}")
            p_count_lbl.config(text=str(len(self.cfg.get("platformlar", []))))
            _pills_guncelle()

        def _p_ekle():
            yeni = v_p_yeni.get().strip()
            if not yeni:
                return
            plat = self.cfg.setdefault("platformlar", [])
            if yeni not in plat:
                plat.append(yeni)
                cfg_kaydet(self.cfg)
            _p_listele()
            v_p_yeni.set("")
            idx = plat.index(yeni)
            p_lb.selection_clear(0, "end")
            p_lb.selection_set(idx)
            p_lb.see(idx)
            _p_sec()

        def _p_sil():
            sel = p_lb.curselection()
            if not sel:
                return
            isim = self.cfg["platformlar"][sel[0]]
            if messagebox.askyesno("Sil", f"'{isim}' platformu ve tüm sistemleri silinsin mi?", parent=dlg):
                self.cfg["platformlar"].pop(sel[0])
                self.cfg.get("sistemler", {}).pop(isim, None)
                cfg_kaydet(self.cfg)
                _secili_plat["v"] = None
                ps_d_title.config(text="Bir platform seçin")
                ps_d_sub.config(text="Soldaki listeden platform seçerek sistemleri görün")
                _p_listele()
                _sistem_tablosu_doldur()

        def _p_sec(_=None):
            sel = p_lb.curselection()
            if not sel:
                return
            plat = self.cfg["platformlar"][sel[0]]
            _secili_plat["v"] = plat
            sis_n2 = len(self.cfg.get("sistemler", {}).get(plat, []))
            ps_d_title.config(text=f"{plat} — Sistemler")
            ps_d_sub.config(text=f"{sis_n2} kayıtlı sistem")
            _sistem_tablosu_doldur()

        def _s_dialog_ekle():
            plat = _secili_plat["v"]
            if not plat:
                messagebox.showwarning("Platform Seç", "Önce sol listeden bir platform seçin.", parent=dlg)
                return
            yeni = simpledialog.askstring("Sistem Ekle", f"'{plat}' için yeni sistem adı:", parent=dlg)
            if not yeni or not yeni.strip():
                return
            yeni = yeni.strip()
            sis_lst = self.cfg.setdefault("sistemler", {}).setdefault(plat, [])
            if yeni not in sis_lst:
                sis_lst.append(yeni)
                cfg_kaydet(self.cfg)
            sis_n2 = len(sis_lst)
            ps_d_title.config(text=f"{plat} — Sistemler")
            ps_d_sub.config(text=f"{sis_n2} kayıtlı sistem")
            _sistem_tablosu_doldur()
            _pills_guncelle()

        def _s_sil_by_name(sis_adi):
            plat = _secili_plat["v"]
            if not plat:
                return
            if messagebox.askyesno("Sil", f"'{sis_adi}' sistemi silinsin mi?", parent=dlg):
                sis_lst = self.cfg.get("sistemler", {}).get(plat, [])
                if sis_adi in sis_lst:
                    sis_lst.remove(sis_adi)
                cfg_kaydet(self.cfg)
                _sistem_tablosu_doldur()
                ps_d_sub.config(text=f"{len(sis_lst)} kayıtlı sistem")

        p_lb.bind("<<ListboxSelect>>", _p_sec)
        p_ent.bind("<Return>", lambda e: _p_ekle())

        # ── Sistem listesi (eski referanslar için compat stubs) ───────
        # _s_listele ve s_lb artık kullanılmıyor ama aşağıdaki kodlar referans etmesin diye dummy
        s_lb = None  # artık yok, tablo kullanılıyor

        # Alt bar — shell.pack'ten ÖNCE tanımlanmalı (tkinter pack sırası)
        # Footer zaten yukarıda pack edildi

        _p_listele()

        # ══════════════════════════════════════════════
        # SEKME 2+: mevcut mantık
        # ══════════════════════════════════════════════
        self._urunler_sekmesi(tab_urn, dlg)
        self._ikame_gruplari_sekmesi(tab_ikm, dlg)
        self._sablon_kayitlari_sekmesi(tab_sbl, dlg)

        # Sekmeler yukarıda sidebar bağlamasıyla kuruldu
        return  # _tanimlamalar_dialog bitti — eski kod blokları artık aşağıda yok

    def _tanimlamalar_dialog_eski_compat(self):
        """Bu metod artık kullanılmıyor — eski platform/sistem kodu burada kalıyor."""
        pass

    def _eski_platform_sistem_legacy(self, tab_ps, dlg, s_hdr_plat_dummy=None):
        """Eski platform-sistem UI kodu (artık çağrılmıyor)."""
        pass

    def _dummy_eski_ps(self):
        # Eski s_lb, s_ent, s_inner, s_sb, s_lst compat
        pass

    def _dummy_ps_compat2(self):
        # Eski p_card, s_card compat — artık sidebar design kullanılıyor
        # Bu metodlar kaldırılacak

        # ─── Sağ: Sistem kartı ─────────────────────────
        s_card = None
        s_hdr_f = None
        s_hdr_plat = None
        s_inner = None
        # (eski sistem listesi kodu _dummy_ps_compat2'ye taşındı)

        _p_listele()

        # ══════════════════════════════════════════════
        # SEKME 2+: mevcut mantık
        # ══════════════════════════════════════════════
        self._urunler_sekmesi(tab_urn, dlg)
        self._ikame_gruplari_sekmesi(tab_ikm, dlg)
        self._sablon_kayitlari_sekmesi(tab_sbl, dlg)


    def _tipler_sekmesi(self, parent, dlg_parent):
        tk.Label(parent, text="Platform + Sistem kombinasyonları için tip listeleri tanımlayın. Sayfa 2'de dropdown olarak kullanılır.",
                 bg=S.BG2, fg=S.SUB, font=("Segoe UI", 8), wraplength=700, justify="left", padx=12).pack(anchor="w", pady=(8, 4))

        body = tk.Frame(parent, bg=S.BG2)
        body.pack(fill="both", expand=True, padx=12, pady=(0, 8))
        body.columnconfigure(0, weight=0, minsize=200)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)   # listbox'lar yukarı-aşağı uzasın

        left = tk.Frame(body, bg=S.BG2)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        right = tk.Frame(body, bg=S.BG2)
        right.grid(row=0, column=1, sticky="nsew")

        tk.Label(left, text="PLATFORM", bg=S.BG2, fg=S.ACC, font=S.FB).pack(anchor="w")
        v_plat = tk.StringVar()
        plat_cb = ttk.Combobox(left, textvariable=v_plat, values=self.cfg.get("platformlar", []), state="normal")
        plat_cb.pack(fill="x", pady=(4, 8))

        tk.Label(left, text="SİSTEM", bg=S.BG2, fg=S.ACC, font=S.FB).pack(anchor="w")
        v_sis = tk.StringVar()
        sis_cb = ttk.Combobox(left, textvariable=v_sis, values=[], state="normal")
        sis_cb.pack(fill="x", pady=(4, 8))

        tk.Label(right, text="TİPLER", bg=S.BG2, fg=S.ACC, font=S.FB).pack(anchor="w")
        lst_f = tk.Frame(right, bg=S.BG2)
        lst_f.pack(fill="both", expand=True)
        sb = ttk.Scrollbar(lst_f)
        sb.pack(side="right", fill="y")
        tip_lb = tk.Listbox(lst_f, bg=S.BG3, fg=S.TXT, selectbackground=S.ACC2, bd=0, highlightthickness=0, exportselection=False, yscrollcommand=sb.set)
        tip_lb.pack(side="left", fill="both", expand=True)
        sb.config(command=tip_lb.yview)

        add_f = tk.Frame(right, bg=S.BG2)
        add_f.pack(fill="x", pady=(8, 0))
        v_tip_yeni = tk.StringVar()
        tip_ent = tk.Entry(add_f, textvariable=v_tip_yeni, bg=S.ENT_L, fg=S.TXT_L, relief="flat", bd=2)
        tip_ent.pack(side="left", fill="x", expand=True, ipady=4)

        def _sisleri_yukle(*_):
            sis_cb.config(values=self.cfg.get("sistemler", {}).get(v_plat.get().strip(), []))
            _tipleri_yukle()

        def _tipleri_yukle(*_):
            tip_lb.delete(0, "end")
            for t in tip_listesi_getir(self.cfg, v_plat.get(), v_sis.get()):
                tip_lb.insert("end", f"  {t}")

        def _tip_ekle():
            plat = v_plat.get().strip()
            sis = v_sis.get().strip()
            tip = v_tip_yeni.get().strip()
            if not plat or not sis or not tip:
                messagebox.showwarning("Eksik", "Önce Platform, Sistem ve Tip seç/gir.", parent=dlg_parent)
                return
            key = tip_key(plat, sis)
            self.cfg.setdefault("tipler", {}).setdefault(key, [])
            if tip not in self.cfg["tipler"][key]:
                self.cfg["tipler"][key].append(tip)
                self.cfg["tipler"][key].sort()
                cfg_kaydet(self.cfg)
            v_tip_yeni.set("")
            _tipleri_yukle()

        def _tip_sil():
            plat = v_plat.get().strip()
            sis = v_sis.get().strip()
            sel = tip_lb.curselection()
            if not plat or not sis or not sel:
                return
            key = tip_key(plat, sis)
            tipler = self.cfg.setdefault("tipler", {}).get(key, [])
            for idx in sorted(sel, reverse=True):
                if idx < len(tipler):
                    tipler.pop(idx)
            cfg_kaydet(self.cfg)
            _tipleri_yukle()

        v_plat.trace_add("write", _sisleri_yukle)
        v_sis.trace_add("write", _tipleri_yukle)
        tip_ent.bind("<Return>", lambda e: _tip_ekle())
        ttk.Button(add_f, text="Ekle", style="Accent.TButton", command=_tip_ekle).pack(side="left", padx=(6, 0))
        ttk.Button(right, text="Seçileni Sil", style="Danger.TButton", command=_tip_sil).pack(anchor="w", pady=(8, 0))


    def _excel_format_bilgi_karti(self, parent, title, sheet_name, columns, notes=None):
        kart = tk.Frame(parent, bg=S.BG3, padx=10, pady=8)
        kart.pack(fill="x", padx=12, pady=(0, 8))
        tk.Label(kart, text=title, bg=S.BG3, fg=S.ACC, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        tk.Label(
            kart,
            text=f"Sheet adı: {sheet_name}\nKolonlar: " + " | ".join(columns),
            bg=S.BG3, fg=S.TXT, justify="left", anchor="w",
            font=("Segoe UI", 8)
        ).pack(anchor="w", pady=(2, 0))
        if notes:
            tk.Label(
                kart, text=notes, bg=S.BG3, fg=S.SUB, justify="left", anchor="w",
                font=("Segoe UI", 7)
            ).pack(anchor="w", pady=(4, 0))
        return kart

    
    def _urunler_sekmesi(self, parent, dlg_parent):
        parent.configure(bg=S.APP_BG)

        # Renkli header bar
        hdr = tk.Frame(parent, bg="#B45309", padx=16, pady=12)
        hdr.pack(fill="x")
        tk.Label(hdr, text="📦  Ürün Kataloğu", bg="#B45309", fg="white",
                 font=("Segoe UI", 11, "bold")).pack(side="left")
        tk.Label(hdr, text="Ürün tanım havuzu — katalogdan seçim kolaylığı sağlar",
                 bg="#B45309", fg="#FFD9A0", font=("Segoe UI", 8)).pack(side="left", padx=(12, 0))

        shell = tk.Frame(parent, bg=parent["bg"])
        shell.pack(fill="both", expand=True, padx=12, pady=(8, 10))
        shell.grid_columnconfigure(0, weight=1)
        shell.grid_rowconfigure(3, weight=1)

        info_card = tk.Frame(shell, bg=S.BG3, padx=10, pady=8)
        info_card.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        tk.Label(info_card, text="Excel formatı — Ürün yükleme", bg=S.BG3, fg=S.ACC, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        tk.Label(
            info_card,
            text="Sheet adı: urunler\nKolonlar: parca_no | parca_adi_tr | parca_adi_en | nsn | uretici_kodu | birim",
            bg=S.BG3, fg=S.TXT, justify="left", anchor="w",
            font=("Segoe UI", 8)
        ).pack(anchor="w", pady=(2, 0))
        tk.Label(
            info_card,
            text="Kolon adları küçük/büyük harf farkıyla tolere edilir. İlk üç kolon zorunludur.",
            bg=S.BG3, fg=S.SUB, justify="left", anchor="w",
            font=("Segoe UI", 7)
        ).pack(anchor="w", pady=(4, 0))

        top = tk.Frame(shell, bg=shell["bg"])
        top.grid(row=2, column=0, sticky="ew", pady=(0, 8))
        top.grid_columnconfigure(0, weight=1)
        v_ara = tk.StringVar()
        _solid_entry(top, textvariable=v_ara).grid(row=0, column=0, sticky="ew", ipady=5)

        tree_f = tk.Frame(shell, bg=S.BG2)
        tree_f.grid(row=3, column=0, sticky="nsew", pady=(0, 8))
        tree_f.grid_columnconfigure(0, weight=1)
        tree_f.grid_rowconfigure(0, weight=1)

        sb_y = ttk.Scrollbar(tree_f)
        sb_y.grid(row=0, column=1, sticky="ns")

        cols = ("pno", "tr", "en", "nsn", "urt", "birim")
        tree = ttk.Treeview(tree_f, columns=cols, show="headings", yscrollcommand=sb_y.set, height=8)
        sb_y.config(command=tree.yview)
        for col, head, w in [("pno","Parça No",140),("tr","Ad TR",200),("en","Ad EN",200),("nsn","NSN",120),("urt","Üretici",120),("birim","Birim",70)]:
            tree.heading(col, text=head)
            tree.column(col, width=w, anchor="w")
        tree.grid(row=0, column=0, sticky="nsew")

        form = tk.Frame(shell, bg=shell["bg"])
        form.grid(row=4, column=0, sticky="ew", pady=(0, 8))
        for i in range(6):
            form.grid_columnconfigure(i, weight=1)

        v_pno = tk.StringVar(); v_tr = tk.StringVar(); v_en = tk.StringVar()
        v_nsn = tk.StringVar(); v_urt = tk.StringVar(); v_birim = tk.StringVar(value="Adet")
        for i, (lbl, var) in enumerate([("Parça No", v_pno), ("Ad TR", v_tr), ("Ad EN", v_en), ("NSN", v_nsn), ("Üretici Kodu", v_urt), ("Birim", v_birim)]):
            c = tk.Frame(form, bg=form["bg"])
            c.grid(row=0, column=i, sticky="ew", padx=3)
            tk.Label(c, text=lbl, bg=form["bg"], fg=S.SUB, font=("Segoe UI",7)).pack(anchor="w")
            _solid_entry(c, textvariable=var).pack(fill="x", ipady=5)

        def _liste_yenile(*_):
            q = _normalize_key(v_ara.get())
            tree.delete(*tree.get_children())
            for urun in self.cfg.get("urunler", []):
                if q and q not in _normalize_key(urun.get("parca_no", "") + " " + urun.get("ad_tr", "") + " " + urun.get("ad_en", "")):
                    continue
                tree.insert("", "end", iid=urun["id"], values=(urun.get("parca_no",""), urun.get("ad_tr",""), urun.get("ad_en",""), urun.get("nsn",""), urun.get("uretici_kodu",""), urun.get("birim","Adet")))

        def _secili_yukle(_=None):
            sel = tree.selection()
            if not sel:
                return
            urun = next((u for u in self.cfg.get("urunler", []) if u.get("id") == sel[0]), None)
            if not urun:
                return
            v_pno.set(urun.get("parca_no", ""))
            v_tr.set(urun.get("ad_tr", ""))
            v_en.set(urun.get("ad_en", ""))
            v_nsn.set(urun.get("nsn", ""))
            v_urt.set(urun.get("uretici_kodu", ""))
            v_birim.set(urun.get("birim", "Adet"))

        def _kaydet():
            try:
                urun_ekle_veya_guncelle(self.cfg, v_pno.get(), v_tr.get(), v_en.get(), v_nsn.get(), v_urt.get(), birim=v_birim.get() or "Adet")
                _liste_yenile()
            except Exception as e:
                messagebox.showerror("Ürün Hatası", str(e), parent=dlg_parent)

        def _sil():
            sel = tree.selection()
            if not sel:
                return
            sid = sel[0]
            self.cfg["urunler"] = [u for u in self.cfg.get("urunler", []) if u.get("id") != sid]
            cfg_kaydet(self.cfg)
            _liste_yenile()

        def _ice_aktar():
            yol = filedialog.askopenfilename(parent=dlg_parent, title="Ürün Excel'i Seç", filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tümü", "*.*")])
            if not yol:
                return
            try:
                ozet = urunleri_excelden_ice_aktar(self.cfg, yol)
                # self.cfg bellekte güncel, kaydet
                cfg_kaydet(self.cfg)
                self._snap_cache.clear()
                _liste_yenile()
                messagebox.showinfo(
                    "İçe Aktarma Tamamlandı",
                    f"Eklendi: {ozet['eklendi']}\n"
                    f"Güncellendi: {ozet['guncellendi']}\n"
                    f"Atlandı: {ozet['atlandi']}",
                    parent=dlg_parent
                )
            except Exception as e:
                messagebox.showerror("İçe Aktarma Hatası", str(e), parent=dlg_parent)

        def _ornek_excel_indir():
            hedef = filedialog.asksaveasfilename(
                parent=dlg_parent,
                title="Örnek Ürün Exceli Kaydet",
                defaultextension=".xlsx",
                initialfile="urunler_ornek.xlsx",
                filetypes=[("Excel", "*.xlsx")]
            )
            if not hedef:
                return
            _save_example_excel(
                hedef,
                "urunler",
                ["parca_no", "parca_adi_tr", "parca_adi_en", "nsn", "uretici_kodu", "birim"],
                [["AVI-001-A", "AVI Bileşen 001 Varyant A", "AVI Component 001 Variant A", "1001-2001-3001", "MFG-AVI-02", "Adet"]]
            )
            messagebox.showinfo("Hazır", "Örnek ürün Excel dosyası oluşturuldu.", parent=dlg_parent)

        btns = tk.Frame(shell, bg=shell["bg"])
        btns.grid(row=5, column=0, sticky="ew")
        btns.grid_columnconfigure(0, weight=1)
        left_btns = tk.Frame(btns, bg=btns["bg"])
        left_btns.grid(row=0, column=0, sticky="w")
        right_btns = tk.Frame(btns, bg=btns["bg"])
        right_btns.grid(row=0, column=1, sticky="e")

        ttk.Button(left_btns, text="Kaydet / Güncelle", style="Accent.TButton", command=_kaydet).pack(side="left")
        ttk.Button(left_btns, text="Sil", style="Danger.TButton", command=_sil).pack(side="left", padx=(6,0))
        ttk.Button(right_btns, text="Örnek Excel İndir", style="SecondaryLight.TButton", command=_ornek_excel_indir).pack(side="right")
        ttk.Button(
            right_btns,
            text="Excel'den Ürün/İkame Yükle",
            style="Flat.TButton",
            command=lambda: self._urun_ikame_toplu_import_dialog(dlg_parent)
        ).pack(side="right", padx=(6, 0))
        ttk.Button(right_btns, text="Excel'den İçe Aktar", style="Flat.TButton", command=_ice_aktar).pack(side="right", padx=(6,0))

        tree.bind("<<TreeviewSelect>>", _secili_yukle)
        v_ara.trace_add("write", lambda *_: _liste_yenile())
        self._urunler_liste_yenile = _liste_yenile
        _liste_yenile()


    def _ikame_gruplari_sekmesi(self, parent, dlg_parent):
        BG  = parent["bg"]
        SRF = S.SURFACE if hasattr(S, "SURFACE") else S.BG2

        # ── Üst araç çubuğu ──────────────────────────────────────────
        toolbar = tk.Frame(parent, bg=BG, padx=12, pady=10)
        toolbar.pack(fill="x")
        title_col = tk.Frame(toolbar, bg=BG)
        title_col.pack(side="left", fill="y")
        tk.Label(title_col, text="Ürün Grupları", bg=BG,
                 fg=S.TXT_D if hasattr(S, "TXT_D") else S.TXT,
                 font=("Segoe UI", 13, "bold")).pack(anchor="w")
        tk.Label(title_col, text="Birbirinin yerine kullanılabilen parçaları gruplayın",
                 bg=BG, fg=S.SUB_D if hasattr(S, "SUB_D") else S.SUB,
                 font=("Segoe UI", 8)).pack(anchor="w")
        btn_col = tk.Frame(toolbar, bg=BG)
        btn_col.pack(side="right", anchor="center")
        ttk.Button(btn_col, text="Örnek Excel İndir", style="SecondaryLight.TButton",
                   command=lambda: _ikame_ornek_excel()).pack(side="right")
        ttk.Button(btn_col, text="Excel'den İçe Aktar", style="Flat.TButton",
                   command=lambda: _ikame_ice_aktar()).pack(side="right", padx=(0, 6))

        tk.Frame(parent, bg=S.BORDER if hasattr(S, "BORDER") else "#D7E0EA",
                 height=1).pack(fill="x")

        # ── Gövde: sol master (grup listesi) + sağ detail ────────────
        body = tk.Frame(parent, bg=BG)
        body.pack(fill="both", expand=True)

        # Sol: Grup master listesi
        left = tk.Frame(body, bg=SRF, width=280,
                        highlightthickness=1,
                        highlightbackground=S.BORDER if hasattr(S, "BORDER") else "#D7E0EA")
        left.pack(side="left", fill="y")
        left.pack_propagate(False)

        l_hdr = tk.Frame(left, bg="#3B1F6B", padx=10, pady=8)
        l_hdr.pack(fill="x")
        tk.Label(l_hdr, text="ÜRÜN GRUPLARI", bg="#3B1F6B", fg="white",
                 font=("Segoe UI", 8, "bold")).pack(side="left")

        # Grup arama
        v_grp_ara = tk.StringVar()
        grp_ara_row = tk.Frame(left, bg=SRF, padx=8, pady=8)
        grp_ara_row.pack(fill="x")
        grp_ara_entry = tk.Entry(
            grp_ara_row, textvariable=v_grp_ara,
            bg=S.ENT_L, fg=S.TXT_L, font=("Segoe UI", 9),
            insertbackground=S.TXT_L, relief="flat", bd=0,
            highlightthickness=1, highlightbackground=S.BORDER if hasattr(S,"BORDER") else "#D7E0EA",
            highlightcolor=S.ACC
        )
        grp_ara_entry.pack(side="left", fill="x", expand=True, ipady=5)
        ttk.Button(grp_ara_row, text="✕", style="Flat.TButton", width=2,
                   command=lambda: v_grp_ara.set("")).pack(side="left", padx=(2, 0))
        tk.Label(left, text="Grup adı ile ara…", bg=SRF,
                 fg=S.SUB, font=("Segoe UI", 7)).pack(anchor="w", padx=8)

        tk.Frame(left, bg=S.BORDER if hasattr(S, "BORDER") else "#D7E0EA", height=1).pack(fill="x")

        grp_list_f = tk.Frame(left, bg=SRF)
        grp_list_f.pack(fill="both", expand=True)
        grp_sb = ttk.Scrollbar(grp_list_f)
        grp_sb.pack(side="right", fill="y")
        grp_lb = tk.Listbox(grp_list_f, bg=SRF, fg=S.TXT,
                             selectbackground="#3B1F6B", selectforeground="white",
                             bd=0, highlightthickness=0, exportselection=False,
                             yscrollcommand=grp_sb.set, cursor="hand2")
        grp_lb.pack(side="left", fill="both", expand=True)
        grp_sb.config(command=grp_lb.yview)

        v_grp_ad = tk.StringVar()
        grp_add_f = tk.Frame(left, bg=SRF, padx=8, pady=8)
        grp_add_f.pack(fill="x")
        _solid_entry(grp_add_f, textvariable=v_grp_ad).pack(side="left", fill="x", expand=True, ipady=5)
        _grp_ekle_btn = ttk.Button(grp_add_f, text="+ Grup", style="Accent.TButton")
        _grp_ekle_btn.pack(side="left", padx=(6, 0))

        tk.Frame(left, bg=S.BORDER if hasattr(S,"BORDER") else "#D7E0EA", height=1).pack(fill="x")
        _grp_sil_btn = ttk.Button(left, text="Grubu Sil", style="Danger.TButton")
        _grp_sil_btn.pack(fill="x", padx=8, pady=8)

        # Sağ: Detail (grup içeriği + katalog arama)
        right = tk.Frame(body, bg=BG)
        right.pack(side="left", fill="both", expand=True)

        # Detail başlık
        r_hdr = tk.Frame(right, bg=BG, padx=12, pady=8)
        r_hdr.pack(fill="x")
        grp_detail_title = tk.Label(r_hdr, text="Bir grup seçin",
                                     bg=BG, fg=S.TXT_D if hasattr(S,"TXT_D") else S.TXT,
                                     font=("Segoe UI", 11, "bold"))
        grp_detail_title.pack(side="left", anchor="w")
        grp_parca_sayisi_lbl = tk.Label(r_hdr, text="",
                                         bg=BG, fg=S.SUB, font=("Segoe UI", 8))
        grp_parca_sayisi_lbl.pack(side="left", padx=(8, 0), anchor="w")

        tk.Frame(right, bg=S.BORDER if hasattr(S, "BORDER") else "#D7E0EA", height=1).pack(fill="x", padx=12)

        # Grup üyeleri listesi
        tk.Label(right, text="GRUPTAKI PARÇALAR",
                 bg=BG, fg=S.SUB, font=("Segoe UI", 7, "bold")).pack(anchor="w", padx=14, pady=(8, 2))

        p_list_f = tk.Frame(right, bg=SRF,
                             highlightthickness=1,
                             highlightbackground=S.BORDER if hasattr(S,"BORDER") else "#D7E0EA")
        p_list_f.pack(fill="both", expand=True, padx=12, pady=(0, 6))
        p_sb = ttk.Scrollbar(p_list_f)
        p_sb.pack(side="right", fill="y")
        part_lb = tk.Listbox(p_list_f, bg=SRF, fg=S.TXT,
                              selectbackground=S.ACC2, bd=0, highlightthickness=0,
                              exportselection=False, yscrollcommand=p_sb.set)
        part_lb.pack(side="left", fill="both", expand=True)
        p_sb.config(command=part_lb.yview)

        # Katalog arama (sadece arama kutusu + popup)
        cat_bar = tk.Frame(right, bg=BG, padx=12)
        cat_bar.pack(fill="x", pady=(0, 4))
        tk.Label(cat_bar, text="Katalogdan parça ekle:",
                 bg=BG, fg=S.SUB, font=("Segoe UI", 7, "bold")).pack(anchor="w", pady=(0, 3))
        v_secim = tk.StringVar()
        cat_search_row = tk.Frame(cat_bar, bg=BG)
        cat_search_row.pack(fill="x")
        sec_entry = tk.Entry(
            cat_search_row, textvariable=v_secim,
            bg=S.ENT_L, fg=S.TXT_L, font=("Segoe UI", 9),
            insertbackground=S.TXT_L, relief="flat", bd=0,
            highlightthickness=1, highlightbackground=S.BORDER if hasattr(S,"BORDER") else "#D7E0EA",
            highlightcolor=S.ACC
        )
        sec_entry.pack(side="left", fill="x", expand=True, ipady=6)
        ttk.Button(cat_search_row, text="Seçili Ekle", style="Flat.TButton",
                   command=lambda: _katalogdan_ekle()).pack(side="left", padx=(6, 0))

        # Popup arama listesi
        sec_popup_frame = tk.Frame(
            dlg_parent, bg=S.BORDER if hasattr(S,"BORDER") else "#D7E0EA",
            bd=1, relief="solid", highlightthickness=0,
        )
        sec_popup_lb = tk.Listbox(
            sec_popup_frame, bg="white", fg=S.TXT, activestyle="none",
            selectbackground=S.ACC2, selectforeground="white",
            bd=0, highlightthickness=0, exportselection=False, height=7,
        )
        sec_popup_sb = ttk.Scrollbar(sec_popup_frame, orient="vertical", command=sec_popup_lb.yview)
        sec_popup_lb.configure(yscrollcommand=sec_popup_sb.set)
        sec_popup_lb.pack(side="left", fill="both", expand=True)
        sec_popup_sb.pack(side="right", fill="y")

        sec_state = {"items": [], "visible": False, "last_selected": None}

        def _sec_popup_hide():
            try:
                sec_popup_frame.place_forget()
            except Exception:
                pass
            sec_state["visible"] = False

        def _sec_popup_show():
            try:
                sec_entry.update_idletasks()
                ex = sec_entry.winfo_rootx() - dlg_parent.winfo_rootx()
                ey = sec_entry.winfo_rooty() - dlg_parent.winfo_rooty()
                ew = sec_entry.winfo_width()
                eh = sec_entry.winfo_height()
                row_h = max(22, eh)
                visible_rows = min(max(len(sec_state["items"]), 1), 7)
                popup_h = max(48, visible_rows * row_h + 4)
                dlg_h = dlg_parent.winfo_height()
                py = ey + eh + 2
                if py + popup_h > dlg_h - 4:
                    py = max(0, ey - popup_h - 2)
                sec_popup_frame.place(x=ex, y=py, width=ew, height=popup_h)
                sec_popup_frame.lift()
            except Exception:
                pass
            sec_state["visible"] = True

        def _sec_popup_fill(query=None, keep_open=True):
            q = v_secim.get().strip() if query is None else str(query).strip()
            vals = urun_arama_sonuclari(self.cfg, q, limit=30) if q else urun_arama_sonuclari(self.cfg, "", limit=30)
            sec_state["items"] = list(vals)
            sec_popup_lb.delete(0, "end")
            for item in sec_state["items"]:
                sec_popup_lb.insert("end", item)
            if sec_state["items"] and keep_open:
                _sec_popup_show()
            else:
                _sec_popup_hide()

        def _sec_popup_commit(index=None):
            if index is None:
                sel = sec_popup_lb.curselection()
                if not sel:
                    return
                index = sel[0]
            if 0 <= index < len(sec_state["items"]):
                value = sec_state["items"][index]
                v_secim.set(value)
                sec_state["last_selected"] = value
            _sec_popup_hide()
            sec_entry.focus_set()
            sec_entry.icursor("end")

        def _sec_on_keyrelease(event=None):
            nav = {"Up", "Down", "Return", "Escape", "Tab", "Prior", "Next"}
            if event is not None and event.keysym in nav:
                return
            _sec_popup_fill()

        def _sec_on_down(event=None):
            if not sec_state["visible"]:
                _sec_popup_fill(keep_open=True)
            if sec_state["items"]:
                if not sec_popup_lb.curselection():
                    sec_popup_lb.selection_set(0)
                    sec_popup_lb.activate(0)
                sec_popup_lb.focus_set()
            return "break"

        def _sec_on_up(event=None):
            if sec_state["visible"]:
                cur = sec_popup_lb.curselection()
                if cur:
                    idx = max(0, cur[0] - 1)
                else:
                    idx = 0
                sec_popup_lb.selection_clear(0, "end")
                sec_popup_lb.selection_set(idx)
                sec_popup_lb.activate(idx)
                sec_popup_lb.see(idx)
                sec_popup_lb.focus_set()
            return "break"

        def _sec_on_return(event=None):
            if sec_state["visible"] and sec_popup_lb.size() > 0:
                cur = sec_popup_lb.curselection()
                idx = cur[0] if cur else 0
                _sec_popup_commit(idx)
                return "break"

        def _sec_on_escape(event=None):
            _sec_popup_hide()
            sec_entry.focus_set()
            return "break"

        def _sec_popup_motion(event=None):
            if event is None:
                return
            idx = sec_popup_lb.nearest(event.y)
            if idx >= 0:
                sec_popup_lb.selection_clear(0, "end")
                sec_popup_lb.selection_set(idx)
                sec_popup_lb.activate(idx)

        def _sec_popup_click(event=None):
            if event is not None:
                idx = sec_popup_lb.nearest(event.y)
                if idx >= 0:
                    _sec_popup_commit(idx)
            else:
                cur = sec_popup_lb.curselection()
                if cur:
                    _sec_popup_commit(cur[0])
            return "break"

        def _sec_focus_in(event=None):
            _sec_popup_fill(keep_open=True)

        def _sec_focus_out(event=None):
            def _check():
                try:
                    focused = self.focus_get()
                    if focused not in (sec_entry, sec_popup_lb, sec_popup_frame):
                        _sec_popup_hide()
                except Exception:
                    _sec_popup_hide()
            cat_bar.after(200, _check)

        sec_entry.bind("<KeyRelease>", _sec_on_keyrelease, add="+")
        sec_entry.bind("<Down>", _sec_on_down, add="+")
        sec_entry.bind("<Up>", _sec_on_up, add="+")
        sec_entry.bind("<Return>", _sec_on_return, add="+")
        sec_entry.bind("<Escape>", _sec_on_escape, add="+")
        sec_entry.bind("<FocusIn>", _sec_focus_in, add="+")
        sec_entry.bind("<FocusOut>", _sec_focus_out, add="+")
        sec_popup_lb.bind("<Motion>", _sec_popup_motion, add="+")
        sec_popup_lb.bind("<Button-1>", _sec_popup_click, add="+")
        sec_popup_lb.bind("<Return>", lambda e: _sec_on_return(e), add="+")
        sec_popup_lb.bind("<Escape>", _sec_on_escape, add="+")
        sec_popup_lb.bind("<FocusOut>", _sec_focus_out, add="+")

        # Seçileni sil alt bar
        alt_btns = tk.Frame(right, bg=BG, padx=12)
        alt_btns.pack(fill="x", pady=(4, 8))
        ttk.Button(alt_btns, text="Seçileni Sil", style="Danger.TButton",
                   command=lambda: _parca_sil()).pack(side="left")

        # ── İş mantığı fonksiyonları ───────────────────────────────────

        def _secili_grup():
            sel = grp_lb.curselection()
            if not sel:
                return None
            idx = sel[0]
            gruplar = self.cfg.get("ikame_gruplari", [])
            return gruplar[idx] if idx < len(gruplar) else None

        def _parca_satiri(pno):
            ur = urun_getir(self.cfg, pno)
            return urun_gorunum(ur) if ur else pno

        def _parcalari_yenile(*_):
            part_lb.delete(0, "end")
            grp = _secili_grup()
            if not grp:
                grp_detail_title.config(text="Bir grup seçin")
                grp_parca_sayisi_lbl.config(text="")
                return
            n = len(grp.get("parcalar", []))
            grp_detail_title.config(text=grp.get("ad", ""))
            grp_parca_sayisi_lbl.config(text=f"{n} parça")
            for pno in grp.get("parcalar", []):
                part_lb.insert("end", f"  {_parca_satiri(pno)}")

        def _gruplari_yenile(secili_id=None):
            gruplar = self.cfg.get("ikame_gruplari", [])
            grp_lb.delete(0, "end")
            ara = _normalize_key(v_grp_ara.get()) if v_grp_ara.get().strip() else ""
            sec_idx = None
            gosterilen = []
            for grp in gruplar:
                if ara and ara not in _normalize_key(grp.get("ad", "")):
                    continue
                gosterilen.append(grp)
                grp_lb.insert("end", f"  {grp.get('ad','Grup')}")
                if secili_id and grp.get("id") == secili_id:
                    sec_idx = len(gosterilen) - 1
            _sec_popup_fill(keep_open=False)
            if sec_idx is not None:
                grp_lb.selection_clear(0, "end")
                grp_lb.selection_set(sec_idx)
                grp_lb.see(sec_idx)
            _parcalari_yenile()

        v_grp_ara.trace_add("write", lambda *_: _gruplari_yenile())
        self._ikame_gruplari_yenile = _gruplari_yenile

        def _grup_ekle():
            ad = v_grp_ad.get().strip()
            if not ad:
                return
            yeni_id = sablon_id_uret()
            self.cfg.setdefault("ikame_gruplari", []).append(
                {"id": yeni_id, "ad": ad, "parcalar": [], "aktif": True})
            cfg_kaydet(self.cfg)
            v_grp_ad.set("")
            _gruplari_yenile(secili_id=yeni_id)

        def _grup_sil():
            sel = grp_lb.curselection()
            if not sel:
                return
            ara = _normalize_key(v_grp_ara.get()) if v_grp_ara.get().strip() else ""
            if ara:
                gruplar = self.cfg.get("ikame_gruplari", [])
                gosterilen = [g for g in gruplar if ara in _normalize_key(g.get("ad", ""))]
                if sel[0] < len(gosterilen):
                    hedef_id = gosterilen[sel[0]].get("id")
                    self.cfg["ikame_gruplari"] = [g for g in gruplar if g.get("id") != hedef_id]
            else:
                self.cfg["ikame_gruplari"].pop(sel[0])
            cfg_kaydet(self.cfg)
            _gruplari_yenile()

        def _gruba_parca_ekle(pno):
            grp = _secili_grup()
            pno = str(pno).strip()
            if not grp or not pno:
                return
            nk = _normalize_key(pno)
            secili_id = grp.get("id")
            for g in self.cfg.get("ikame_gruplari", []):
                for mevcut in g.get("parcalar", []):
                    if _normalize_key(mevcut) == nk and g.get("id") != grp.get("id"):
                        messagebox.showwarning("Çakışma", f"{pno} başka bir grupta zaten tanımlı.", parent=dlg_parent)
                        return
            if all(_normalize_key(x) != nk for x in grp.get("parcalar", [])):
                grp.setdefault("parcalar", []).append(pno)
                cfg_kaydet(self.cfg)
            _gruplari_yenile(secili_id=secili_id)

        def _katalogdan_ekle():
            sec = v_secim.get().strip()
            if not sec:
                return
            pno = sec.split("|")[0].strip()
            _gruba_parca_ekle(pno)
            v_secim.set("")
            _sec_popup_hide()
            _sec_popup_fill("", keep_open=False)
            sec_entry.focus_set()
            sec_entry.icursor("end")

        def _hizli_ekle():
            try:
                _yeni, ur = urun_ekle_veya_guncelle(self.cfg, v_pno.get(), v_tr.get(), v_en.get())
                _gruba_parca_ekle(ur.get("parca_no", ""))
                v_pno.set(""); v_tr.set(""); v_en.set("")
                _sec_popup_fill("", keep_open=False)
            except Exception as e:
                messagebox.showerror("Ürün Hatası", str(e), parent=dlg_parent)

        def _parca_sil():
            grp = _secili_grup()
            sel = part_lb.curselection()
            if not grp or not sel:
                return
            for idx in sorted(sel, reverse=True):
                if idx < len(grp.get("parcalar", [])):
                    grp["parcalar"].pop(idx)
            cfg_kaydet(self.cfg)
            _parcalari_yenile()

        def _ikame_ice_aktar():
            yol = filedialog.askopenfilename(parent=dlg_parent, title="Ürün Grubu Excel'i Seç",
                                              filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tümü", "*.*")])
            if not yol:
                return
            try:
                ozet = import_ikame_gruplari_from_excel(yol)
                self.cfg = cfg_oku()
                self._snap_cache.clear()
                _gruplari_yenile()
                p = ozet.get("stats", {})
                messagebox.showinfo("İçe Aktarma Tamamlandı",
                                    f"İşlenen: {p.get('processed',0)}\n"
                                    f"Oluşturulan: {p.get('created',0)}\n"
                                    f"Güncellenen: {p.get('updated',0)}\n"
                                    f"Atlandı: {p.get('skipped',0)}", parent=dlg_parent)
            except Exception as e:
                messagebox.showerror("İçe Aktarma Hatası", str(e), parent=dlg_parent)

        def _ikame_ornek_excel():
            hedef = filedialog.asksaveasfilename(
                parent=dlg_parent, title="Örnek Ürün Grubu Exceli Kaydet",
                defaultextension=".xlsx", initialfile="urun_gruplari_ornek.xlsx",
                filetypes=[("Excel", "*.xlsx")])
            if not hedef:
                return
            _save_example_excel(hedef, "ikame_gruplari", ["grup_adi", "parca_no"],
                                 [["AVI-GRP-001", "AVI-001-A"], ["AVI-GRP-001", "AVI-001-B"],
                                  ["AVI-GRP-002", "AVI-002-A"]])
            messagebox.showinfo("Hazır", "Örnek ürün grubu Excel dosyası oluşturuldu.", parent=dlg_parent)

        grp_lb.bind("<<ListboxSelect>>", _parcalari_yenile)
        _grp_ekle_btn.config(command=_grup_ekle)
        _grp_sil_btn.config(command=_grup_sil)
        _gruplari_yenile()

    def _urun_ikame_toplu_import_dialog(self, parent):
        dlg = tk.Toplevel(parent)
        dlg.title("Excel'den Ürün/İkame Yükle")
        dlg.geometry("860x700")
        dlg.minsize(760, 620)
        dlg.resizable(True, True)
        dlg.configure(bg=S.BG)
        dlg.transient(parent)
        dlg.grab_set()

        tk.Label(
            dlg, text="Excel'den Ürün/İkame Yükle",
            bg=S.BG, fg=S.TXT, font=("Segoe UI", 11, "bold"),
            padx=20, pady=8
        ).pack(anchor="w")
        tk.Label(
            dlg,
            text="Ayni Excel dosyasindaki 'urunler' ve 'ikame_gruplari' sheet'lerini "
                 "once onizler, onayinizla mevcut tanim havuzuna kaydeder.",
            bg=S.BG, fg=S.SUB, font=("Segoe UI", 8), padx=20
        ).pack(anchor="w")

        bilgi = tk.Frame(dlg, bg=S.BG3, padx=12, pady=8)
        bilgi.pack(fill="x", padx=12, pady=(8, 0))
        tk.Label(bilgi, text="Beklenen Excel yapısı", bg=S.BG3, fg=S.ACC, font=("Segoe UI", 8, "bold")).pack(anchor="w")
        tk.Label(
            bilgi,
            text="1) urunler  →  parca_no | parca_adi_tr | parca_adi_en | nsn | uretici_kodu\n"
                 "2) ikame_gruplari  →  grup_adi | parca_no\n"
                 "Not: Önizleme tablosundaki sütun mantığı ile aynı isimleri kullanın.",
            bg=S.BG3, fg=S.TXT, justify="left", anchor="w", font=("Segoe UI", 8)
        ).pack(anchor="w", pady=(2, 0))

        form = tk.Frame(dlg, bg=S.BG2, padx=16, pady=10)
        form.pack(fill="x", padx=12, pady=(8, 4))

        v_yol = tk.StringVar()
        state = {"preview_result": None, "save_result": None, "busy": False}

        r_yol = tk.Frame(form, bg=S.BG2)
        r_yol.pack(fill="x", pady=3)
        tk.Label(
            r_yol, text="Excel Dosyasi", bg=S.BG2, fg=S.SUB,
            font=("Segoe UI", 8), width=16, anchor="w"
        ).pack(side="left")
        _solid_entry(r_yol, textvariable=v_yol, readonly=True).pack(side="left", fill="x", expand=True, ipady=5)

        durum_card = tk.Frame(dlg, bg=S.BG3, padx=12, pady=8)
        durum_card.pack(fill="x", padx=12)
        v_durum = tk.StringVar(value="Hazır")
        tk.Label(
            durum_card, text="Import durumu",
            bg=S.BG3, fg=S.TXT, font=("Segoe UI", 9, "bold"), anchor="w"
        ).pack(anchor="w")
        durum_satiri = tk.Label(
            durum_card, textvariable=v_durum,
            bg=S.BG3, fg=S.SUB, font=("Segoe UI", 8, "bold"), anchor="w"
        )
        durum_satiri.pack(anchor="w", pady=(2, 6))

        tk.Label(
            durum_card, text="Önizleme Sonucu",
            bg=S.BG3, fg=S.ACC, font=("Segoe UI", 8, "bold"), anchor="w"
        ).pack(anchor="w")
        preview_mesajlar = tk.Text(
            durum_card, bg=S.BG3, fg=S.TXT, font=("Segoe UI", 8), height=5,
            relief="flat", bd=0, state="disabled", wrap="word"
        )
        preview_mesajlar.pack(fill="x", pady=(2, 6))

        tk.Label(
            durum_card, text="Kayıt Sonucu",
            bg=S.BG3, fg=S.ACC, font=("Segoe UI", 8, "bold"), anchor="w"
        ).pack(anchor="w")
        save_mesajlar = tk.Text(
            durum_card, bg=S.BG3, fg=S.TXT, font=("Segoe UI", 8), height=5,
            relief="flat", bd=0, state="disabled", wrap="word"
        )
        save_mesajlar.pack(fill="x")
        for widget in (preview_mesajlar, save_mesajlar):
            widget.tag_config("hata", foreground=S.ERR)
            widget.tag_config("uyari", foreground=S.WARN)
            widget.tag_config("bilgi", foreground=S.OK)
            widget.tag_config("sub", foreground=S.SUB)

        ozet_f = tk.Frame(dlg, bg=S.BG2)
        ozet_f.pack(fill="both", expand=True, padx=12, pady=(4, 0))
        tk.Label(
            ozet_f, text="Import Özeti",
            bg=S.BG2, fg=S.ACC, font=("Segoe UI", 9, "bold"),
            padx=8, pady=4
        ).pack(anchor="w")

        tree_f = tk.Frame(ozet_f, bg=S.BG2)
        tree_f.pack(fill="both", expand=True, padx=6, pady=(0, 4))
        sb_y = ttk.Scrollbar(tree_f)
        sb_y.pack(side="right", fill="y")
        cols = ("bolum", "islenen", "gecerli", "atlanan", "durum")
        heads = ("Bölüm", "İşlenen", "Geçerli", "Atlanan", "Durum")
        widths = (180, 90, 90, 90, 180)
        ozet_tree = ttk.Treeview(
            tree_f, columns=cols, show="headings",
            yscrollcommand=sb_y.set, height=6
        )
        sb_y.config(command=ozet_tree.yview)
        for col, head, width in zip(cols, heads, widths):
            ozet_tree.heading(col, text=head)
            ozet_tree.column(col, width=width, minwidth=60, anchor="w")
        ozet_tree.pack(fill="both", expand=True)

        def _durum_guncelle(metin, renk=None):
            v_durum.set(metin)
            durum_satiri.config(fg=renk or S.SUB)

        def _text_temizle(widget):
            widget.configure(state="normal")
            widget.delete("1.0", "end")
            widget.configure(state="disabled")

        def _text_yaz(widget, metin, tag=""):
            widget.configure(state="normal")
            widget.insert("end", metin + "\n", tag)
            widget.configure(state="disabled")

        def _toplu_mesajlar(data, alan):
            if not data:
                return []
            if alan in ("warnings", "errors"):
                sonuc = []
                for key in ("products_result", "groups_result"):
                    sonuc.extend(list((data.get(key) or {}).get(alan) or []))
                return sonuc
            return []

        def _ozet_agaci_guncelle(preview_result):
            ozet_tree.delete(*ozet_tree.get_children())
            if not preview_result:
                return
            for bolum, veri in (
                ("Ürünler", preview_result.get("products_result") or {}),
                ("İkame Grupları", preview_result.get("groups_result") or {}),
            ):
                stats = veri.get("stats", {})
                if veri.get("errors"):
                    durum = "Hata var"
                elif veri.get("warnings"):
                    durum = "Uyarılar var"
                elif veri.get("rows"):
                    durum = "Hazır"
                else:
                    durum = "Veri yok"
                ozet_tree.insert(
                    "", "end",
                    values=(
                        bolum,
                        stats.get("processed", 0),
                        len(veri.get("rows") or []),
                        stats.get("skipped", 0),
                        durum,
                    )
                )

        def _preview_temizle():
            _text_temizle(preview_mesajlar)

        def _save_temizle():
            _text_temizle(save_mesajlar)

        def _reset_preview(invalidated=False):
            if state.get("busy"):
                return
            state["preview_result"] = None
            state["save_result"] = None
            _preview_temizle()
            _save_temizle()
            ozet_tree.delete(*ozet_tree.get_children())
            btn_import.config(state="disabled", style="Flat.TButton")
            if invalidated and v_yol.get().strip():
                _text_yaz(
                    preview_mesajlar,
                    "Bu önizleme artık geçersiz; dosya alanı değiştiği için yeniden önizleme yapın.",
                    "uyari"
                )
                _durum_guncelle("Önizleme geçersiz", S.WARN)
            else:
                _text_yaz(preview_mesajlar, "Henüz önizleme yapılmadı.", "sub")
                _text_yaz(save_mesajlar, "Henüz kayıt yapılmadı.", "sub")
                _durum_guncelle("Hazır", S.SUB)

        def _dosya_sec():
            yol = filedialog.askopenfilename(
                parent=dlg,
                title="Ürün/İkame Excel Dosyasını Seç",
                filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tümü", "*.*")]
            )
            if yol:
                v_yol.set(yol)
                _reset_preview(invalidated=True)

        ttk.Button(r_yol, text="Seç", style="Flat.TButton",
                   command=_dosya_sec).pack(side="left", padx=(6, 0))
        tk.Label(form, text="İpucu: Excel dosyasını yol kutusuna sürükleyip bırakabilirsiniz.", bg=S.BG2, fg=S.SUB, font=("Segoe UI", 7)).pack(anchor="w", pady=(2, 4))
        if DND_FILES and hasattr(ent_yol, "drop_target_register"):
            try:
                ent_yol.drop_target_register(DND_FILES)
                def _drop_excel(event):
                    data = str(event.data).strip()
                    if data.startswith("{") and data.endswith("}"):
                        data = data[1:-1]
                    v_yol.set(data)
                    _reset_preview(invalidated=True)
                    _onizle()
                ent_yol.dnd_bind("<<Drop>>", _drop_excel)
            except Exception:
                pass

        def _onizle():
            yol = v_yol.get().strip()
            if not yol:
                messagebox.showwarning("Eksik", "Önce Excel dosyası seçin.", parent=dlg)
                return

            _preview_temizle()
            _save_temizle()
            _durum_guncelle("Önizleme oluşturuluyor", S.SUB)
            dlg.update_idletasks()

            sonuc = _preview_urun_ve_ikame_from_excel(yol)
            state["preview_result"] = sonuc
            state["save_result"] = None
            _ozet_agaci_guncelle(sonuc)

            urunler = sonuc.get("products_result") or {}
            gruplar = sonuc.get("groups_result") or {}
            uyarilar = _toplu_mesajlar(sonuc, "warnings")
            hatalar = _toplu_mesajlar(sonuc, "errors")
            gecerli_toplam = len(urunler.get("rows") or []) + len(gruplar.get("rows") or [])

            _text_yaz(
                preview_mesajlar,
                f"Ürünler: {len(urunler.get('rows') or [])} geçerli satır | "
                f"İkame Grupları: {len(gruplar.get('rows') or [])} geçerli satır",
                "sub"
            )

            if hatalar:
                _durum_guncelle("Hata oluştu", S.ERR)
                _text_yaz(
                    preview_mesajlar,
                    f"✘ Önizleme başarısız: {len(hatalar)} hata bulundu.",
                    "hata"
                )
                for err in hatalar[:10]:
                    _text_yaz(preview_mesajlar, f"✘ {err}", "hata")
                kalan = len(hatalar) - min(len(hatalar), 10)
                if kalan > 0:
                    _text_yaz(preview_mesajlar, f"… {kalan} ek hata daha var.", "sub")
                return

            if gecerli_toplam == 0:
                _durum_guncelle("Önizleme oluşturuldu", S.WARN)
                _text_yaz(preview_mesajlar, "⚠ İçe aktarılacak geçerli satır bulunamadı.", "uyari")
                return

            if uyarilar:
                _durum_guncelle("Önizleme oluşturuldu", S.WARN)
                _text_yaz(
                    preview_mesajlar,
                    "⚠ Önizleme uyarıları var ama kayıt yapılabilir.",
                    "uyari"
                )
                _text_yaz(preview_mesajlar, f"⚠ Uyarı sayısı: {len(uyarilar)}", "uyari")
                for warn in uyarilar[:10]:
                    _text_yaz(preview_mesajlar, f"⚠ {warn}", "uyari")
                kalan = len(uyarilar) - min(len(uyarilar), 10)
                if kalan > 0:
                    _text_yaz(preview_mesajlar, f"… {kalan} ek uyarı daha var.", "sub")
            else:
                _durum_guncelle("Önizleme oluşturuldu", S.OK)
                _text_yaz(preview_mesajlar, "✔ Önizleme temiz. Kayıt yapılabilir.", "bilgi")

            _text_yaz(
                preview_mesajlar,
                f"Toplam işlenecek satır: {gecerli_toplam}",
                "sub"
            )
            btn_import.config(state="normal", style="Success.TButton")

        def _ice_aktar():
            preview = state.get("preview_result")
            if not preview or _toplu_mesajlar(preview, "errors"):
                messagebox.showwarning(
                    "Önizleme Gerekli",
                    "Kaydetmeden önce geçerli bir önizleme oluşturun.",
                    parent=dlg
                )
                return

            urun_sayisi = len((preview.get("products_result") or {}).get("rows") or [])
            grup_sayisi = len((preview.get("groups_result") or {}).get("rows") or [])
            if urun_sayisi + grup_sayisi == 0:
                messagebox.showwarning("Kayıt Yok", "İçe aktarılacak geçerli satır bulunamadı.", parent=dlg)
                return

            onay = (
                f"Ürünler: {urun_sayisi} satır\n"
                f"İkame Grupları: {grup_sayisi} satır\n\n"
                "İçe aktarma başlatılsın mı?"
            )
            if not messagebox.askyesno("Toplu İçe Aktarma", onay, parent=dlg):
                return

            state["busy"] = True
            btn_onizle.config(state="disabled")
            btn_import.config(state="disabled", style="Flat.TButton")
            _save_temizle()
            _durum_guncelle("Kaydediliyor", S.SUB)
            dlg.update_idletasks()

            kayit = import_urun_ve_ikame_from_excel(v_yol.get().strip())
            state["save_result"] = kayit
            state["busy"] = False
            btn_onizle.config(state="normal")

            urun_sonuc = kayit.get("products_result") or {}
            grup_sonuc = kayit.get("groups_result") or {}
            urun_stats = urun_sonuc.get("stats", {})
            grup_stats = grup_sonuc.get("stats", {})
            hatalar = list(urun_sonuc.get("errors") or []) + list(grup_sonuc.get("errors") or [])
            uyarilar = list(urun_sonuc.get("warnings") or []) + list(grup_sonuc.get("warnings") or [])
            degisen_toplam = (
                urun_stats.get("created", 0) + urun_stats.get("updated", 0) +
                grup_stats.get("created", 0) + grup_stats.get("updated", 0)
            )

            if degisen_toplam:
                self.cfg = cfg_oku()
                if hasattr(self, "_urunler_liste_yenile"):
                    self._urunler_liste_yenile()
                if hasattr(self, "_ikame_gruplari_yenile"):
                    self._ikame_gruplari_yenile()

            if degisen_toplam and not hatalar:
                _durum_guncelle("Başarılı", S.OK)
                _text_yaz(
                    save_mesajlar,
                    f"✔ İçe aktarma tamamlandı. {degisen_toplam} kayıt oluşturuldu/güncellendi.",
                    "bilgi"
                )
            elif degisen_toplam and hatalar:
                _durum_guncelle("Kısmi başarı", S.WARN)
                _text_yaz(
                    save_mesajlar,
                    f"⚠ Kısmi başarı: {degisen_toplam} kayıt işlendi, {len(hatalar)} hata oluştu.",
                    "uyari"
                )
                btn_import.config(state="normal", style="Success.TButton")
            elif not hatalar:
                _durum_guncelle("Tamamlandı", S.WARN)
                _text_yaz(
                    save_mesajlar,
                    "⚠ İçe aktarma tamamlandı ancak uygulanacak yeni/güncel kayıt bulunamadı.",
                    "uyari"
                )
                btn_import.config(state="normal", style="Success.TButton")
            else:
                _durum_guncelle("Hata oluştu", S.ERR)
                _text_yaz(save_mesajlar, "✘ İçe aktarma tamamlanamadı.", "hata")
                btn_import.config(state="normal", style="Success.TButton")

            _text_yaz(
                save_mesajlar,
                f"Ürünler → işlendi: {urun_stats.get('processed', 0)}, "
                f"yeni: {urun_stats.get('created', 0)}, "
                f"güncellendi: {urun_stats.get('updated', 0)}, "
                f"atlandı: {urun_stats.get('skipped', 0)}",
                "sub"
            )
            _text_yaz(
                save_mesajlar,
                f"İkame Grupları → işlendi: {grup_stats.get('processed', 0)}, "
                f"yeni: {grup_stats.get('created', 0)}, "
                f"güncellendi: {grup_stats.get('updated', 0)}, "
                f"atlandı: {grup_stats.get('skipped', 0)}",
                "sub"
            )
            if uyarilar:
                _text_yaz(save_mesajlar, f"⚠ Uyarı sayısı: {len(uyarilar)}", "uyari")
                for warn in uyarilar[:8]:
                    _text_yaz(save_mesajlar, f"⚠ {warn}", "uyari")
                kalan = len(uyarilar) - min(len(uyarilar), 8)
                if kalan > 0:
                    _text_yaz(save_mesajlar, f"… {kalan} ek uyarı daha var.", "sub")
            if hatalar:
                for err in hatalar[:8]:
                    _text_yaz(save_mesajlar, f"✘ {err}", "hata")
                kalan = len(hatalar) - min(len(hatalar), 8)
                if kalan > 0:
                    _text_yaz(save_mesajlar, f"… {kalan} ek hata daha var.", "sub")

        tk.Frame(dlg, bg=S.SEP, height=1).pack(side="bottom", fill="x", padx=12, pady=(6, 0))
        btn_f = tk.Frame(dlg, bg=S.BG)
        btn_f.pack(side="bottom", fill="x", padx=12, pady=8)
        ttk.Button(btn_f, text="Kapat", style="Flat.TButton",
                   command=dlg.destroy).pack(side="left")
        btn_onizle = ttk.Button(btn_f, text="Önizle", style="Accent.TButton",
                                command=_onizle)
        btn_onizle.pack(side="left", padx=(8, 0))
        btn_import = ttk.Button(
            btn_f, text="İçe Aktar", style="Flat.TButton",
            command=_ice_aktar, state="disabled"
        )
        btn_import.pack(side="right")

        _reset_preview(invalidated=False)

    # ════════════════════════════════════════════════════
    #  [YENİ v4.1] Şablon Kayıtları Sekmesi
    # ════════════════════════════════════════════════════

    def _sablon_kayitlari_sekmesi(self, parent, dlg_parent):
        """Şablon kayıtları sekmesini doldurur."""
        # Renkli header bar
        hdr = tk.Frame(parent, bg="#0F4C81", padx=16, pady=12)
        hdr.pack(fill="x")
        tk.Label(hdr, text="📋  Şablon Kayıtları", bg="#0F4C81", fg="white",
                 font=("Segoe UI", 11, "bold")).pack(side="left")
        tk.Label(hdr, text="Platform + Sistem + Tip → şablon Excel eşleştirmeleri",
                 bg="#0F4C81", fg="#BAD7F5", font=("Segoe UI", 8)).pack(side="left", padx=(12, 0))

        # ── Treeview: mevcut kayıtlar ──
        tree_f = tk.Frame(parent, bg=S.BG2)
        tree_f.pack(fill="both", expand=True, padx=12, pady=(0, 6))

        sb_y = ttk.Scrollbar(tree_f)
        sb_y.pack(side="right", fill="y")
        sb_x = ttk.Scrollbar(tree_f, orient="horizontal")
        sb_x.pack(side="bottom", fill="x")

        cols = ("platform", "sistem", "tip", "dosya", "durum")
        self._sbl_tree = ttk.Treeview(tree_f, columns=cols, show="headings",
                                       yscrollcommand=sb_y.set,
                                       xscrollcommand=sb_x.set, height=8)
        sb_y.config(command=self._sbl_tree.yview)
        sb_x.config(command=self._sbl_tree.xview)
        for col, head, w in zip(
                cols, ("Platform", "Sistem", "Tip", "Dosya Yolu", "Durum"),
                (110, 160, 100, 320, 70)):
            self._sbl_tree.heading(col, text=head)
            self._sbl_tree.column(col, width=w, minwidth=50, anchor="w")
        self._sbl_tree.pack(fill="both", expand=True)
        self._sbl_tree.tag_configure("ok",   foreground=S.OK)
        self._sbl_tree.tag_configure("warn", foreground=S.WARN)

        def _liste_yenile():
            self._sbl_tree.delete(*self._sbl_tree.get_children())
            for kayit in self.cfg.get("sablonlar", []):
                dosya_kisa = os.path.basename(kayit.get("dosya_yolu", ""))
                var_mi     = os.path.isfile(kayit.get("dosya_yolu", ""))
                ozet       = kayit.get("ozet", {})
                if not var_mi:
                    durum = "✘ Dosya yok"
                    tag   = "warn"
                elif ozet.get("hata_sayisi", 0) > 0:
                    durum = f"⚠ {ozet['hata_sayisi']} hata"
                    tag   = "warn"
                elif ozet.get("parca_sayisi", 0) > 0:
                    modtxt = "Bağımsız" if kayit.get("miktar_modu") == "bagimsiz" else "Bağımlı"
                    durum = f"✔ {ozet['parca_sayisi']} parça / {modtxt}"
                    tag   = "ok"
                else:
                    durum = "✔ Geçerli"
                    tag   = "ok"
                self._sbl_tree.insert("", "end",
                    iid=kayit["id"],
                    values=(kayit["platform"], kayit["sistem"],
                            kayit["tip"], dosya_kisa, durum),
                    tags=(tag,))

        # ── Alt butonlar ──
        btn_row = tk.Frame(parent, bg=S.BG2)
        btn_row.pack(fill="x", padx=12, pady=(0, 8))

        def _kayit_ekle():
            self._sablon_ekle_dialog(dlg_parent, _liste_yenile)

        def _toplu_import():
            self._sablon_toplu_import_dialog(dlg_parent, _liste_yenile)

        def _kayit_sil():
            sel = self._sbl_tree.selection()
            if not sel:
                messagebox.showinfo("Seçim Yok", "Silinecek kayıt seçin.", parent=dlg_parent)
                return
            if messagebox.askyesno("Sil", f"{len(sel)} şablon kaydı silinsin mi?",
                                    parent=dlg_parent):
                for sid in sel:
                    sablon_sil(self.cfg, sid)
                _liste_yenile()

        def _kayit_duzenle():
            sel = self._sbl_tree.selection()
            if not sel:
                messagebox.showinfo("Seçim Yok", "Düzenlenecek kaydı seçin.", parent=dlg_parent)
                return
            sid = sel[0]
            kayit = next((x for x in self.cfg.get("sablonlar", []) if x["id"] == sid), None)
            if kayit:
                self._sablon_ekle_dialog(dlg_parent, _liste_yenile, duzenle=kayit)

        ttk.Button(btn_row, text="+ Şablon Ekle", style="Accent.TButton",
                   command=_kayit_ekle).pack(side="left", padx=(0, 4))
        ttk.Button(btn_row, text="Excel'den Toplu Şablon Yükle", style="Flat.TButton",
                   command=_toplu_import).pack(side="left", padx=(0, 4))
        ttk.Button(btn_row, text="Düzenle", style="Flat.TButton",
                   command=_kayit_duzenle).pack(side="left", padx=(0, 4))
        ttk.Button(btn_row, text="Sil", style="Danger.TButton",
                   command=_kayit_sil).pack(side="left")

        _liste_yenile()

    def _sablon_ekle_dialog(self, parent, yenile_fn, duzenle=None):
        """
        [YENİ v4.2] Şablon ekle/düzenle dialog.
        Akış: Form → Dosya Seç → Doğrula → Önizle → Kaydet
        Kullanıcı doğrulama yapmadan kaydedemez.
        """
        dlg = tk.Toplevel(parent)
        dlg.title("Şablon Kaydı" if not duzenle else "Şablon Düzenle")
        dlg.geometry("860x700")
        dlg.minsize(780, 640)
        dlg.resizable(True, True)
        dlg.configure(bg=S.BG)
        dlg.transient(parent)
        dlg.grab_set()

        # Başlık
        tk.Label(dlg, text="Şablon Kaydı" if not duzenle else "Şablon Düzenle",
                 bg=S.BG, fg=S.TXT, font=("Segoe UI", 11, "bold"),
                 padx=20, pady=8).pack(anchor="w")
        tk.Label(dlg,
                 text="Platform + Sistem + Tip seçin, şablon dosyasını seçin, "
                      "Doğrula'ya tıklayın ve Kaydet ile onaylayın.",
                 bg=S.BG, fg=S.SUB, font=("Segoe UI", 8), padx=20).pack(anchor="w")

        # ── Üst form ──────────────────────────────────────────────
        form = tk.Frame(dlg, bg=S.BG2, padx=16, pady=10)
        form.pack(fill="x", padx=12, pady=(8, 4))

        v_plat = tk.StringVar(value=duzenle["platform"]    if duzenle else "")
        v_sis  = tk.StringVar(value=duzenle["sistem"]      if duzenle else "")
        v_tip  = tk.StringVar(value=duzenle["tip"]          if duzenle else "")
        v_yol  = tk.StringVar(value=duzenle["dosya_yolu"]  if duzenle else "")
        v_miktar_modu = tk.StringVar(value=(duzenle.get("miktar_modu", "bagimli") if duzenle else "bagimli"))
        _dogrulama_sonucu = {"v": None}   # doğrulama dict'i tutulur
        _kaydet_aktif     = {"v": False}  # Doğrulama olmadan kayıt yok

        def _satir_form(etiket, widget_fn):
            r = tk.Frame(form, bg=S.BG2)
            r.pack(fill="x", pady=3)
            tk.Label(r, text=etiket, bg=S.BG2, fg=S.SUB,
                     font=("Segoe UI", 8), width=16, anchor="w").pack(side="left")
            w = widget_fn(r)
            w.pack(side="left", fill="x", expand=True, ipady=4)
            return w

        platlar = self.cfg.get("platformlar", [])
        plat_cb = _satir_form("Platform",
            lambda r: ttk.Combobox(r, textvariable=v_plat, values=platlar,
                                   font=S.F, state="normal"))

        def _sis_guncelle(*_):
            p = v_plat.get().strip()
            sis_lst = self.cfg.get("sistemler", {}).get(p, [])
            sis_cb.config(values=sis_lst)

        sis_cb = _satir_form("Sistem",
            lambda r: ttk.Combobox(r, textvariable=v_sis, font=S.F, state="normal"))
        v_plat.trace_add("write", _sis_guncelle)
        _sis_guncelle()

        _satir_form("Tip",
            lambda r: tk.Entry(r, textvariable=v_tip, bg=S.ENT_L, fg=S.TXT_L,
                               font=S.F, insertbackground=S.TXT_L,
                               relief="flat", bd=2))

        _miktar_modu_etiket = tk.StringVar(value=("Miktar Bağımsız" if v_miktar_modu.get()=="bagimsiz" else "Miktar Bağımlı"))
        _satir_form("Miktar Modu",
            lambda r: ttk.Combobox(r, textvariable=_miktar_modu_etiket,
                                   values=[m[1] for m in SABLON_MIKTAR_MODLARI],
                                   font=S.F, state="readonly"))

        def _miktar_modu_sync(*_):
            v_miktar_modu.set("bagimsiz" if _miktar_modu_etiket.get() == "Miktar Bağımsız" else "bagimli")
        _miktar_modu_etiket.trace_add("write", _miktar_modu_sync)

        # Dosya satırı
        r_yol = tk.Frame(form, bg=S.BG2)
        r_yol.pack(fill="x", pady=3)
        tk.Label(r_yol, text="Şablon Dosyası", bg=S.BG2, fg=S.SUB,
                 font=("Segoe UI", 8), width=16, anchor="w").pack(side="left")
        tk.Entry(r_yol, textvariable=v_yol, bg=S.ENT_L, fg=S.TXT_L,
                 font=S.F, insertbackground=S.TXT_L, relief="flat", bd=2,
                 state="readonly").pack(side="left", fill="x", expand=True, ipady=4)

        def _dosya_sec():
            y = filedialog.askopenfilename(parent=dlg,
                title="Şablon Dosyasını Seç",
                filetypes=[("Excel", "*.xlsx"), ("Tümü", "*.*")])
            if y:
                v_yol.set(y)
                _dogrulama_sonucu["v"] = None
                _kaydet_aktif["v"] = False
                btn_kaydet.config(state="disabled", style="Flat.TButton")
                _durum_temizle()

        ttk.Button(r_yol, text="Seç", style="Flat.TButton",
                   command=_dosya_sec).pack(side="left", padx=(6, 0))

        # ── Durum paneli ──────────────────────────────────────────
        durum_card = tk.Frame(dlg, bg=S.BG3, padx=12, pady=8)
        durum_card.pack(fill="x", padx=12)
        durum_baslik = tk.Label(durum_card, text="Doğrulama bekleniyor.",
                                bg=S.BG3, fg=S.SUB, font=("Segoe UI", 9, "bold"),
                                anchor="w")
        durum_baslik.pack(anchor="w")
        # Mesaj satırları (hata, uyarı, bilgi)
        durum_mesajlar = tk.Text(durum_card, bg=S.BG3, fg=S.TXT,
                                 font=("Segoe UI", 8), height=3,
                                 relief="flat", bd=0, state="disabled",
                                 wrap="word")
        durum_mesajlar.pack(fill="x", pady=(4, 0))
        durum_mesajlar.tag_config("hata",   foreground=S.ERR)
        durum_mesajlar.tag_config("uyari",  foreground=S.WARN)
        durum_mesajlar.tag_config("bilgi",  foreground=S.OK)
        durum_mesajlar.tag_config("sub",    foreground=S.SUB)

        def _durum_temizle():
            durum_mesajlar.configure(state="normal")
            durum_mesajlar.delete("1.0", "end")
            durum_mesajlar.configure(state="disabled")
            durum_baslik.config(text="Doğrulama bekleniyor.", fg=S.SUB)

        def _durum_yaz(metin, tag=""):
            durum_mesajlar.configure(state="normal")
            durum_mesajlar.insert("end", metin + "\n", tag)
            durum_mesajlar.configure(state="disabled")

        # ── Önizleme — parça tablosu ──────────────────────────────
        on_frame = tk.Frame(dlg, bg=S.BG2)
        on_frame.pack(fill="both", expand=True, padx=12, pady=(4, 0))

        on_baslik = tk.Label(on_frame, text="Şablon Önizlemesi",
                             bg=S.BG2, fg=S.ACC, font=("Segoe UI", 9, "bold"),
                             padx=8, pady=4)
        on_baslik.pack(anchor="w")

        on_tree_f = tk.Frame(on_frame, bg=S.BG2)
        on_tree_f.pack(fill="both", expand=True, padx=6, pady=(0, 4))
        on_sb_y = ttk.Scrollbar(on_tree_f)
        on_sb_y.pack(side="right", fill="y")
        on_sb_x = ttk.Scrollbar(on_tree_f, orient="horizontal")
        on_sb_x.pack(side="bottom", fill="x")

        on_cols   = ("satir", "parca_no", "parca_en", "parca_tr", "miktar", "birim")
        on_heads  = ("Satır", "Parça No", "Parça Adı-EN", "Parça Adı-TR", "Miktar", "Birim")
        on_widths = (48, 100, 180, 180, 80, 80)

        on_tree = ttk.Treeview(on_tree_f, columns=on_cols, show="headings",
                               yscrollcommand=on_sb_y.set,
                               xscrollcommand=on_sb_x.set, height=6)
        on_sb_y.config(command=on_tree.yview)
        on_sb_x.config(command=on_tree.xview)
        for col, head, w in zip(on_cols, on_heads, on_widths):
            on_tree.heading(col, text=head)
            on_tree.column(col, width=w, minwidth=40, anchor="w")
        on_tree.tag_configure("uyari", foreground=S.WARN)
        on_tree.pack(fill="both", expand=True)

        # ── Doğrulama fonksiyonu ──────────────────────────────────
        def _dogrula():
            plat = v_plat.get().strip()
            sis  = v_sis.get().strip()
            tip  = v_tip.get().strip()
            yol  = v_yol.get().strip()

            if not all([plat, sis, tip]):
                messagebox.showwarning("Eksik",
                    "Platform, Sistem ve Tip alanları doldurulmalı.", parent=dlg)
                return
            if not yol:
                messagebox.showwarning("Eksik",
                    "Önce şablon dosyası seçin.", parent=dlg)
                return

            _durum_temizle()
            durum_baslik.config(text="⏳ Doğrulanıyor...", fg=S.SUB)
            dlg.update_idletasks()

            # Detaylı doğrulama
            sonuc = sablon_dogrula_detayli(yol)
            _dogrulama_sonucu["v"] = sonuc

            # Durum başlığı
            if not sonuc["gecerli"]:
                durum_baslik.config(
                    text=f"✘ Geçersiz şablon — {len(sonuc['hatalar'])} kritik hata",
                    fg=S.ERR)
            elif sonuc["uyarilar"] and len(sonuc["uyarilar"]) > 1:
                durum_baslik.config(
                    text=f"⚠ Şablon uyarılı geçerli — {sonuc['parca_sayisi']} parça",
                    fg=S.WARN)
            else:
                durum_baslik.config(
                    text=f"✔ Şablon geçerli — {sonuc['parca_sayisi']} parça",
                    fg=S.OK)

            # Hataları göster
            for h in sonuc["hatalar"]:
                _durum_yaz(f"✘ {h}", "hata")
            # Uyarıları göster
            for u in sonuc["uyarilar"]:
                _durum_yaz(f"⚠ {u}", "uyari")
            # Eksik başlıklar
            if sonuc["eksik_basliklar"]:
                _durum_yaz(
                    f"  Eksik: {', '.join(sonuc['eksik_basliklar'])}", "sub")

            secili_mod_etiket = "Miktar Bağımsız" if v_miktar_modu.get() == "bagimsiz" else "Miktar Bağımlı"
            _durum_yaz(f"ℹ Miktar modu: {secili_mod_etiket}", "sub")

            # Çakışma kontrolü
            cakisma = sablon_cakisma_kontrol(
                self.cfg, plat, sis, tip, sonuc["parca_sayisi"])
            if cakisma:
                _durum_yaz(f"ℹ {cakisma['mesaj']}", "sub")

            # Önizleme tablosunu doldur
            on_tree.delete(*on_tree.get_children())
            birim_uyumsuz = []
            for p in sonuc["ilk_parcalar"]:
                tag = "uyari" if not p.get("no") else ""
                # Ürün kartındaki birim ile şablondaki birimi karşılaştır
                sablon_birim = str(p.get("birim", "")).strip() or "Adet"
                kart_urun = next((u for u in self.cfg.get("urunler", [])
                                  if _normalize_key(u.get("parca_no","")) == _normalize_key(p.get("no",""))), None)
                if kart_urun:
                    kart_birim = str(kart_urun.get("birim", "")).strip() or "Adet"
                    if kart_birim != sablon_birim:
                        birim_uyumsuz.append(f"{p.get('no','')} → kart:{kart_birim} / şablon:{sablon_birim}")
                on_tree.insert("", "end",
                    values=(p.get("satir", ""), p.get("no", ""), p.get("en", ""), p.get("tr", ""),
                            p.get("miktar", ""), sablon_birim),
                    tags=(tag,))
            if birim_uyumsuz:
                _durum_yaz(f"⚠ Birim uyumsuzluğu ({len(birim_uyumsuz)} parça) — kayıt birim günceller:", "warn")
                for _bu in birim_uyumsuz[:5]:
                    _durum_yaz(f"   {_bu}", "warn")

            if len(sonuc["ilk_parcalar"]) < sonuc["parca_sayisi"]:
                on_baslik.config(
                    text=f"Şablon Önizlemesi  (ilk {len(sonuc['ilk_parcalar'])} / "
                         f"toplam {sonuc['parca_sayisi']} parça gösteriliyor)")
            else:
                on_baslik.config(
                    text=f"Şablon Önizlemesi  ({sonuc['parca_sayisi']} parça)")

            # Kaydet butonu: sadece geçerliyse aktif
            if sonuc["gecerli"]:
                _kaydet_aktif["v"] = True
                btn_kaydet.config(state="normal", style="Success.TButton")
            else:
                _kaydet_aktif["v"] = False
                btn_kaydet.config(state="disabled", style="Flat.TButton")

        # ── Kaydet fonksiyonu ─────────────────────────────────────
        def _kaydet():
            if not _kaydet_aktif["v"]:
                messagebox.showwarning("Doğrulama Gerekli",
                    "Kaydetmeden önce 'Doğrula' butonuna tıklayın.", parent=dlg)
                return
            sonuc = _dogrulama_sonucu["v"]
            if not sonuc or not sonuc["gecerli"]:
                messagebox.showerror("Geçersiz Şablon",
                    "Şablon geçersiz. Kayıt yapılamaz.", parent=dlg)
                return

            plat = v_plat.get().strip()
            sis  = v_sis.get().strip()
            tip  = v_tip.get().strip()
            yol  = v_yol.get().strip()

            # Çakışma varsa onay al
            cakisma = sablon_cakisma_kontrol(self.cfg, plat, sis, tip,
                                              sonuc["parca_sayisi"])
            if cakisma:
                if not messagebox.askyesno("Şablon Güncelleniyor",
                        cakisma["mesaj"] + "\n\nYine de güncellensin mi?",
                        parent=dlg):
                    return

            # Düzenleme modunda eski kaydı sil
            if duzenle:
                sablon_sil(self.cfg, duzenle["id"])

            eklendi, guncellendi, yeni_id = sablon_ekle_veya_guncelle(
                self.cfg, plat, sis, tip, yol, ozet=sonuc.get("ozet"), miktar_modu=v_miktar_modu.get())

            urun_sync = urun_kartlarini_sablondan_guncelle(self.cfg, sonuc.get("parcalar", []), save_cfg=True)

            # Şablondaki her parça için birim bilgisini ürün kartına kaydet
            for p in (sonuc.get("parcalar") or []):
                pno    = str(p.get("parca_no", "")).strip()
                ptr    = str(p.get("parca_tr", "")).strip()
                pen    = str(p.get("parca_en", "")).strip()
                birim_p = str(p.get("birim", "")).strip() or "Adet"
                if pno and ptr and pen:
                    urun_ekle_veya_guncelle(
                        self.cfg, pno, ptr, pen,
                        birim=birim_p,
                        save_cfg=False,
                    )
            cfg_kaydet(self.cfg)

            msg = "Güncellendi" if guncellendi else "Kaydedildi"
            durum_baslik.config(
                text=f"✔ {msg}: {os.path.basename(yol)}", fg=S.OK)
            # Cache temizle → yeni snap yüklensin
            self._snap_cache.pop(yol, None)
            yenile_fn()
            dlg.after(900, dlg.destroy)

        # ── Alt butonlar ──────────────────────────────────────────
        tk.Frame(dlg, bg=S.SEP, height=1).pack(side="bottom", fill="x", padx=12, pady=(6, 0))
        btn_f = tk.Frame(dlg, bg=S.BG)
        btn_f.pack(side="bottom", fill="x", padx=12, pady=8)

        ttk.Button(btn_f, text="İptal", style="Flat.TButton",
                   command=dlg.destroy).pack(side="left")
        ttk.Button(btn_f, text="Doğrula", style="Accent.TButton",
                   command=_dogrula).pack(side="left", padx=(8, 0))
        btn_kaydet = ttk.Button(btn_f, text="Kaydet", style="Flat.TButton",
                                command=_kaydet, state="disabled")
        btn_kaydet.pack(side="right")

        # Düzenleme modunda otomatik doğrula
        if duzenle and duzenle.get("dosya_yolu"):
            dlg.after(200, _dogrula)

    def _sablon_toplu_import_dialog(self, parent, yenile_fn):
        dlg = tk.Toplevel(parent)
        dlg.title("Excel'den Toplu Şablon Yükle")
        dlg.geometry("900x720")
        dlg.minsize(820, 500)
        dlg.resizable(True, True)
        dlg.configure(bg=S.BG)
        dlg.transient(parent)
        dlg.grab_set()

        # ── Alt butonlar — her zaman görünür ──────────────
        tk.Frame(dlg, bg=S.SEP, height=1).pack(side="bottom", fill="x")
        btn_f = tk.Frame(dlg, bg=S.BG)
        btn_f.pack(side="bottom", fill="x", padx=12, pady=8)

        # ── Scrollable içerik alanı ──────────────────────
        _outer = tk.Frame(dlg, bg=S.BG)
        _outer.pack(fill="both", expand=True)
        _dlg_sb = ttk.Scrollbar(_outer)
        _dlg_sb.pack(side="right", fill="y")
        _dlg_cvs = tk.Canvas(_outer, bg=S.BG, highlightthickness=0,
                              yscrollcommand=_dlg_sb.set)
        _dlg_cvs.pack(side="left", fill="both", expand=True)
        _dlg_sb.config(command=_dlg_cvs.yview)
        _dlg_inner = tk.Frame(_dlg_cvs, bg=S.BG)
        _dlg_win = _dlg_cvs.create_window((0, 0), window=_dlg_inner, anchor="nw")
        _dlg_inner.bind("<Configure>",
            lambda e: _dlg_cvs.configure(scrollregion=_dlg_cvs.bbox("all")))
        _dlg_cvs.bind("<Configure>",
            lambda e: _dlg_cvs.itemconfig(_dlg_win, width=e.width))
        _dlg_cvs.bind("<MouseWheel>",
            lambda e: _dlg_cvs.yview_scroll(-1*(e.delta//120), "units"))
        dlg_content = _dlg_inner   # bundan sonra tüm widget'lar buraya pack'lenir

        tk.Label(
            dlg_content, text="Excel'den Toplu Şablon Yükle",
            bg=S.BG, fg=S.TXT, font=("Segoe UI", 11, "bold"),
            padx=20, pady=8
        ).pack(anchor="w")
        tk.Label(
            dlg_content,
            text="Tek bir Excel dosyasindaki tipleri ayristirir, sonucu ozetler ve onayinizla "
                 "mevcut sablon kayit sistemine kaydeder.",
            bg=S.BG, fg=S.SUB, font=("Segoe UI", 8), padx=20
        ).pack(anchor="w")

        form = tk.Frame(dlg_content, bg=S.BG2, padx=16, pady=10)
        form.pack(fill="x", padx=12, pady=(8, 4))

        v_yol = tk.StringVar()
        v_plat = tk.StringVar()
        v_sis = tk.StringVar()
        v_miktar_modu = tk.StringVar(value="bagimli")
        _miktar_modu_etiket = tk.StringVar(value="Miktar Bağımlı")
        state = {"preview_result": None, "save_result": None, "is_saving": False}

        def _satir_form(etiket, widget_fn):
            r = tk.Frame(form, bg=S.BG2)
            r.pack(fill="x", pady=3)
            tk.Label(r, text=etiket, bg=S.BG2, fg=S.SUB,
                     font=("Segoe UI", 8), width=16, anchor="w").pack(side="left")
            w = widget_fn(r)
            w.pack(side="left", fill="x", expand=True, ipady=4)
            return w

        platlar = self.cfg.get("platformlar", [])
        _satir_form(
            "Platform",
            lambda r: ttk.Combobox(r, textvariable=v_plat, values=platlar, font=S.F, state="normal")
        )

        def _sis_guncelle(*_):
            p = v_plat.get().strip()
            sis_lst = self.cfg.get("sistemler", {}).get(p, [])
            sis_cb.config(values=sis_lst)

        sis_cb = _satir_form(
            "Sistem",
            lambda r: ttk.Combobox(r, textvariable=v_sis, font=S.F, state="normal")
        )
        v_plat.trace_add("write", _sis_guncelle)
        _sis_guncelle()

        def _miktar_modu_sync(*_):
            v_miktar_modu.set(
                "bagimsiz" if _miktar_modu_etiket.get() == "Miktar Bağımsız" else "bagimli"
            )

        _miktar_modu_etiket.trace_add("write", _miktar_modu_sync)
        _satir_form(
            "Miktar Modu",
            lambda r: ttk.Combobox(
                r, textvariable=_miktar_modu_etiket,
                values=[m[1] for m in SABLON_MIKTAR_MODLARI],
                font=S.F, state="readonly"
            )
        )

        r_yol = tk.Frame(form, bg=S.BG2)
        r_yol.pack(fill="x", pady=3)
        tk.Label(r_yol, text="Excel Dosyası", bg=S.BG2, fg=S.SUB,
                 font=("Segoe UI", 8), width=16, anchor="w").pack(side="left")
        tk.Entry(
            r_yol, textvariable=v_yol, bg=S.ENT_L, fg=S.TXT_L, font=S.F,
            insertbackground=S.TXT_L, relief="flat", bd=2, state="readonly"
        ).pack(side="left", fill="x", expand=True, ipady=4)

        durum_card = tk.Frame(dlg_content, bg=S.BG3, padx=12, pady=8)
        durum_card.pack(fill="x", padx=12)
        v_durum = tk.StringVar(value="Hazır")
        durum_baslik = tk.Label(
            durum_card, text="Bulk import durumu",
            bg=S.BG3, fg=S.TXT, font=("Segoe UI", 9, "bold"), anchor="w"
        )
        durum_baslik.pack(anchor="w")
        durum_satiri = tk.Label(
            durum_card, textvariable=v_durum,
            bg=S.BG3, fg=S.SUB, font=("Segoe UI", 8, "bold"), anchor="w"
        )
        durum_satiri.pack(anchor="w", pady=(2, 6))

        preview_lbl = tk.Label(
            durum_card, text="Önizleme Sonucu",
            bg=S.BG3, fg=S.ACC, font=("Segoe UI", 8, "bold"), anchor="w"
        )
        preview_lbl.pack(anchor="w")
        preview_mesajlar = tk.Text(
            durum_card, bg=S.BG3, fg=S.TXT, font=("Segoe UI", 8), height=4,
            relief="flat", bd=0, state="disabled", wrap="word"
        )
        preview_mesajlar.pack(fill="x", pady=(2, 6))

        save_lbl = tk.Label(
            durum_card, text="Kayıt Sonucu",
            bg=S.BG3, fg=S.ACC, font=("Segoe UI", 8, "bold"), anchor="w"
        )
        save_lbl.pack(anchor="w")
        save_mesajlar = tk.Text(
            durum_card, bg=S.BG3, fg=S.TXT, font=("Segoe UI", 8), height=4,
            relief="flat", bd=0, state="disabled", wrap="word"
        )
        save_mesajlar.pack(fill="x", pady=(2, 0))
        for widget in (preview_mesajlar, save_mesajlar):
            widget.tag_config("hata", foreground=S.ERR)
            widget.tag_config("uyari", foreground=S.WARN)
            widget.tag_config("bilgi", foreground=S.OK)
            widget.tag_config("sub", foreground=S.SUB)

        on_frame = tk.Frame(dlg_content, bg=S.BG2)
        on_frame.pack(fill="x", padx=12, pady=(4, 8))
        on_baslik = tk.Label(
            on_frame, text="Import Özeti",
            bg=S.BG2, fg=S.ACC, font=("Segoe UI", 9, "bold"),
            padx=8, pady=4
        )
        on_baslik.pack(anchor="w")

        on_tree_f = tk.Frame(on_frame, bg=S.BG2)
        on_tree_f.pack(fill="x", padx=6, pady=(0, 4))
        on_sb_y = ttk.Scrollbar(on_tree_f)
        on_sb_y.pack(side="right", fill="y")
        on_sb_x = ttk.Scrollbar(on_tree_f, orient="horizontal")
        on_sb_x.pack(side="bottom", fill="x")
        on_cols = ("tip", "adet", "toplam", "mod")
        on_heads = ("Tip", "Parça", "Toplam Fiziksel Satır", "Miktar Modu")
        on_widths = (180, 90, 150, 120)
        on_tree = ttk.Treeview(
            on_tree_f, columns=on_cols, show="headings",
            yscrollcommand=on_sb_y.set, xscrollcommand=on_sb_x.set, height=7
        )
        on_sb_y.config(command=on_tree.yview)
        on_sb_x.config(command=on_tree.xview)
        for col, head, w in zip(on_cols, on_heads, on_widths):
            on_tree.heading(col, text=head)
            on_tree.column(col, width=w, minwidth=60, anchor="w")
        on_tree.pack(fill="both", expand=True)

        def _durum_guncelle(metin, renk=None):
            v_durum.set(metin)
            durum_satiri.config(fg=renk or S.SUB)

        def _text_temizle(widget):
            widget.configure(state="normal")
            widget.delete("1.0", "end")
            widget.configure(state="disabled")

        def _text_yaz(widget, metin, tag=""):
            widget.configure(state="normal")
            widget.insert("end", metin + "\n", tag)
            widget.configure(state="disabled")

        def _preview_temizle():
            _text_temizle(preview_mesajlar)

        def _save_temizle():
            _text_temizle(save_mesajlar)

        def _reset_preview():
            if state.get("is_saving"):
                return
            state["preview_result"] = None
            state["save_result"] = None
            on_tree.delete(*on_tree.get_children())
            on_baslik.config(text="Import Özeti")
            # btn_kaydet dialog sonunda tanımlandığı için guard koy
            try:
                btn_kaydet.config(state="disabled", style="Flat.TButton")
            except NameError:
                pass
            _preview_temizle()
            _save_temizle()
            if v_yol.get().strip():
                _text_yaz(
                    preview_mesajlar,
                    "Bu önizleme artık geçersiz; alanlar değiştiği için yeniden önizleme yapın.",
                    "uyari"
                )
                _durum_guncelle("Önizleme geçersiz", S.WARN)
            else:
                _durum_guncelle("Hazır", S.SUB)

        # Trace'ler dosya seçimden SONRA eklenecek (aşağıda btn'lar tanımlandıktan sonra)

        def _dosya_sec():
            y = filedialog.askopenfilename(
                parent=dlg,
                title="Toplu Şablon Excel Dosyasını Seç",
                filetypes=[("Excel", "*.xlsx *.xlsm"), ("Tümü", "*.*")]
            )
            if y:
                v_yol.set(y)
                _reset_preview()

        ttk.Button(r_yol, text="Seç", style="Flat.TButton",
                   command=_dosya_sec).pack(side="left", padx=(6, 0))

        def _onizle():
            yol = v_yol.get().strip()
            plat = v_plat.get().strip()
            sis = v_sis.get().strip()
            if not yol:
                messagebox.showwarning("Eksik", "Önce Excel dosyası seçin.", parent=dlg)
                return
            if not plat or not sis:
                messagebox.showwarning("Eksik", "Platform ve Sistem seçilmelidir.", parent=dlg)
                return

            _reset_preview()
            _durum_guncelle("Önizleme oluşturuluyor", S.SUB)
            dlg.update_idletasks()

            sonuc = excel_template_import(yol, plat, sis, quantity_mode=v_miktar_modu.get())
            state["preview_result"] = sonuc
            state["save_result"] = None
            _preview_temizle()
            _save_temizle()
            _text_yaz(preview_mesajlar, build_bulk_import_test_summary(sonuc), "sub")

            if sonuc.get("errors"):
                _durum_guncelle("Hata oluştu", S.ERR)
                _text_yaz(
                    preview_mesajlar,
                    f"✘ Önizleme başarısız: {len(sonuc['errors'])} hata bulundu.",
                    "hata"
                )
                for err in sonuc["errors"]:
                    _text_yaz(preview_mesajlar, f"✘ {err}", "hata")
                for warn in sonuc.get("warnings", [])[:12]:
                    _text_yaz(preview_mesajlar, f"⚠ {warn}", "uyari")
                return

            tipler = sonuc.get("templates_by_tip", {})
            stats = sonuc.get("stats", {})
            warnings = list(sonuc.get("warnings", []))

            if not tipler:
                _durum_guncelle("Önizleme oluşturuldu", S.WARN)
                _text_yaz(preview_mesajlar, "⚠ Kaydedilecek tip bulunamadı.", "uyari")
                for warn in warnings[:12]:
                    _text_yaz(preview_mesajlar, f"⚠ {warn}", "uyari")
                return

            _durum_guncelle("Önizleme oluşturuldu", S.OK if not warnings else S.WARN)
            _text_yaz(
                preview_mesajlar,
                f"✔ {stats.get('tip_count', len(tipler))} tip bulundu, "
                f"{stats.get('valid_rows', 0)} geçerli satır işlendi.",
                "bilgi" if not warnings else "uyari"
            )
            if warnings:
                _text_yaz(preview_mesajlar, "⚠ Önizleme uyarıları var ama kayıt yapılabilir.", "uyari")
                _text_yaz(preview_mesajlar, f"⚠ Uyarı sayısı: {len(warnings)}", "uyari")
                for warn in warnings[:12]:
                    _text_yaz(preview_mesajlar, f"⚠ {warn}", "uyari")
                kalan = len(warnings) - min(len(warnings), 12)
                if kalan > 0:
                    _text_yaz(preview_mesajlar, f"… {kalan} ek uyarı daha var.", "sub")
            else:
                _text_yaz(preview_mesajlar, "✔ Önizleme temiz. Kayıt yapılabilir.", "bilgi")

            tip_adlari = []
            for tip, veri in tipler.items():
                tip_adlari.append(tip)
                ozet = veri.get("ozet", {})
                modtxt = "Bağımsız" if veri.get("quantity_mode") == "bagimsiz" else "Bağımlı"
                on_tree.insert(
                    "", "end",
                    values=(
                        tip,
                        ozet.get("parca_sayisi", len(veri.get("items", []))),
                        ozet.get("toplam_fiziksel_satir", 0),
                        modtxt,
                    )
                )
            on_baslik.config(
                text=f"Import Özeti ({len(tip_adlari)} tip: "
                     f"{', '.join(tip_adlari[:6])}" + ("..." if len(tip_adlari) > 6 else "") + ")"
            )
            _text_yaz(
                preview_mesajlar,
                "İşlenecek tipler:\n- " + "\n- ".join(tip_adlari[:10]) +
                ("\n- ..." if len(tip_adlari) > 10 else ""),
                "sub"
            )
            btn_kaydet.config(state="normal", style="Success.TButton")

        def _kaydet():
            sonuc = state.get("preview_result")
            if not sonuc or sonuc.get("errors"):
                messagebox.showwarning(
                    "Önizleme Gerekli",
                    "Kaydetmeden önce geçerli bir import önizlemesi oluşturun.",
                    parent=dlg
                )
                return

            tipler = sonuc.get("templates_by_tip", {})
            if not tipler:
                messagebox.showwarning("Kayıt Yok", "Kaydedilecek tip bulunamadı.", parent=dlg)
                return

            tip_adlari = sorted(tipler.keys())
            onay = (
                f"{len(tip_adlari)} tip için şablon kaydı oluşturulacak/güncellenecek.\n\n"
                f"Tipler: {', '.join(tip_adlari[:8])}"
                + ("..." if len(tip_adlari) > 8 else "")
                + "\n\nDevam edilsin mi?"
            )
            if not messagebox.askyesno("Toplu Şablon Kaydı", onay, parent=dlg):
                return

            state["is_saving"] = True
            btn_onizle.config(state="disabled")
            btn_kaydet.config(state="disabled", style="Flat.TButton")
            _save_temizle()
            _durum_guncelle("Kaydediliyor", S.SUB)
            dlg.update_idletasks()
            kayit_sonucu = save_imported_templates(sonuc, source_file_path=v_yol.get().strip())
            state["save_result"] = kayit_sonucu
            state["is_saving"] = False
            btn_onizle.config(state="normal")
            _text_yaz(save_mesajlar, build_bulk_import_test_summary(sonuc, kayit_sonucu), "sub")

            for err in kayit_sonucu.get("errors", []):
                _text_yaz(save_mesajlar, f"✘ {err}", "hata")

            if kayit_sonucu.get("saved"):
                self.cfg = cfg_oku()
                self._snap_cache.clear()
                yenile_fn()
                saved_tips = [x.get("tip", "") for x in kayit_sonucu.get("saved", []) if x.get("tip")]
                baslik = (
                    f"✔ {len(saved_tips)} şablon kaydedildi/güncellendi."
                    if not kayit_sonucu.get("errors")
                    else f"⚠ Kısmi başarı — {len(saved_tips)} şablon kaydedildi, bazı tiplerde hata oluştu."
                )
                _durum_guncelle(
                    "Başarılı" if not kayit_sonucu.get("errors") else "Kısmi başarı",
                    S.OK if not kayit_sonucu.get("errors") else S.WARN
                )
                _text_yaz(save_mesajlar, baslik, "bilgi" if not kayit_sonucu.get("errors") else "uyari")
                _text_yaz(
                    save_mesajlar,
                    f"✔ Kaydedilen şablon sayısı: {kayit_sonucu['stats'].get('template_count', 0)}",
                    "bilgi"
                )
                _text_yaz(save_mesajlar,
                    f"ℹ Yeni kayıt: {kayit_sonucu['stats'].get('created_count', 0)} | "
                    f"Güncellenen: {kayit_sonucu['stats'].get('updated_count', 0)}",
                    "sub"
                )
                _text_yaz(save_mesajlar,
                    f"ℹ Başarısız tip sayısı: {kayit_sonucu['stats'].get('failed_count', 0)}",
                    "sub"
                )
                if saved_tips:
                    _text_yaz(
                        save_mesajlar,
                        "İşlenen tipler:\n- " + "\n- ".join(saved_tips[:12]) +
                        ("\n- ..." if len(saved_tips) > 12 else ""),
                        "sub"
                    )
                warnings = kayit_sonucu.get("warnings", [])
                preview_warning_count = kayit_sonucu["stats"].get("preview_warning_count", 0)
                if preview_warning_count:
                    _text_yaz(save_mesajlar, f"⚠ Önizleme aşamasından gelen uyarı sayısı: {preview_warning_count}", "uyari")
                if warnings:
                    _text_yaz(save_mesajlar, f"⚠ Kayıt aşaması uyarı sayısı: {len(warnings)}", "uyari")
                    for warn in warnings[:8]:
                        _text_yaz(save_mesajlar, f"⚠ {warn}", "uyari")
                    kalan = len(warnings) - min(len(warnings), 8)
                    if kalan > 0:
                        _text_yaz(save_mesajlar, f"… {kalan} ek kayıt uyarısı daha var.", "sub")
                if kayit_sonucu.get("errors"):
                    btn_kaydet.config(state="normal", style="Success.TButton")
                else:
                    dlg.after(1200, dlg.destroy)
            else:
                _durum_guncelle("Hata oluştu", S.ERR)
                _text_yaz(save_mesajlar, "✘ Kayıt yapılamadı.", "hata")
                btn_kaydet.config(state="normal", style="Success.TButton")

        ttk.Button(btn_f, text="İptal", style="Flat.TButton",
                   command=dlg.destroy).pack(side="left")
        btn_onizle = ttk.Button(btn_f, text="Önizle", style="Accent.TButton",
                                command=_onizle)
        btn_onizle.pack(side="left", padx=(8, 0))
        btn_kaydet = ttk.Button(
            btn_f, text="Kaydet", style="Flat.TButton",
            command=_kaydet, state="disabled"
        )
        btn_kaydet.pack(side="right")
        # Trace'leri burada bağla — btn_kaydet artık tanımlı
        v_plat.trace_add("write", lambda *_: _reset_preview())
        v_sis.trace_add("write", lambda *_: _reset_preview())
        _miktar_modu_etiket.trace_add("write", lambda *_: _reset_preview())

        _text_yaz(preview_mesajlar, "Önizleme sonucu burada gösterilecek.", "sub")
        _text_yaz(save_mesajlar, "Kayıt sonucu burada gösterilecek.", "sub")

    def _klasoru_ac(self):
        klas = self.v_cikti.get()
        if klas and os.path.isdir(klas):
            import subprocess
            if sys.platform == "win32":
                os.startfile(klas)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", klas])
            else:
                subprocess.Popen(["xdg-open", klas])


# ════════════════════════════════════════════════════════


if __name__ == "__main__":
    try:
        # tkinterdnd2 yoksa kullanıcıya bilgi ver ama engelleme
        if not DND_FILES and not _WIN_DND_AVAILABLE:
            import tkinter.messagebox as _mb
            _mb.showwarning(
                "Sürükle-Bırak Desteği",
                "tkinterdnd2 paketi bulunamadı ve Windows DnD etkinleştirilemedi.\n\n"
                "Dosya seçmek için \"Seç\" butonunu kullanabilirsiniz.\n\n"
                "Sürükle-bırak için:\n  pip install tkinterdnd2"
            )
        app = KKLApp()
        app.mainloop()
    except Exception as _e:
        import traceback
        _tb = traceback.format_exc()
        try:
            import tkinter as _tk
            import tkinter.messagebox as _mb
            _r = _tk.Tk()
            _r.withdraw()
            _mb.showerror("Başlatma Hatası", f"Program başlatılırken hata oluştu:\n\n{_tb}")
            _r.destroy()
        except Exception:
            pass
        # Ayrıca log dosyasına da yaz
        try:
            import os as _os
            _log = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), "hata_log.txt")
            with open(_log, "w", encoding="utf-8") as _f:
                _f.write(_tb)
        except Exception:
            pass
