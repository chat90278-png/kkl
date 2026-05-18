
import os
import tkinter as tk
from tkinter import ttk, messagebox

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from theme import S
from ktd_services import ktd_sistem_oku, ktd_tum_sheetler_tara


def _ttk_stil():
    s = ttk.Style()
    s.theme_use("clam")

    for name, bg in [("TFrame", S.BG), ("Card.TFrame", S.BG2)]:
        s.configure(name, background=bg)

    s.configure("TLabel", background=S.BG, foreground=S.TXT, font=S.F)
    s.configure("Card.TLabel", background=S.BG2, foreground=S.TXT, font=S.F)
    s.configure("Sub.TLabel", background=S.BG2, foreground=S.SUB, font=S.FS)
    s.configure("Title.TLabel", background=S.BG, foreground=S.TXT, font=S.FL)

    s.configure("App.TFrame", background=S.APP_BG)
    s.configure("Surface.TFrame", background=S.SURFACE)
    s.configure("SurfaceAlt.TFrame", background=S.SURFACE_ALT)
    s.configure("PageTitle.TLabel", background=S.APP_BG, foreground=S.TXT_D, font=S.PAGE_TITLE)
    s.configure("PageDesc.TLabel", background=S.APP_BG, foreground=S.SUB_D, font=S.F)
    s.configure("SectionTitle.TLabel", background=S.SURFACE, foreground=S.TXT_D, font=S.SECTION_TITLE)
    s.configure("SectionDesc.TLabel", background=S.SURFACE, foreground=S.SUB_D, font=S.FS)
    s.configure("MetricTitle.TLabel", background=S.SURFACE, foreground=S.SUB_D, font=S.LABEL_SM)
    s.configure("MetricValue.TLabel", background=S.SURFACE, foreground=S.TXT_D, font=S.VALUE_LG)

    s.configure(
        "TEntry",
        fieldbackground=S.ENT,
        foreground=S.TXT,
        font=S.F,
        insertcolor=S.TXT,
        borderwidth=0,
        relief="flat",
    )
    s.configure(
        "TCombobox",
        fieldbackground=S.ENT,
        foreground=S.TXT,
        background=S.ENT,
        font=S.F,
        arrowcolor=S.ACC,
    )
    s.map(
        "TCombobox",
        fieldbackground=[("readonly", S.ENT)],
        foreground=[("readonly", S.TXT)],
    )

    for name, bg, fg, ho in [
        ("Accent.TButton", S.ACC, "#FFFFFF", S.BH),
        ("Success.TButton", S.OK, "#FFFFFF", "#49A56E"),
        ("Flat.TButton", S.BG2, S.TXT, S.BG3),
        ("Danger.TButton", "#C63C3C", "#FFFFFF", "#E35A5A"),
        ("Tag.TButton", S.BG3, S.TXT, "#EAF0F7"),
        ("Info.TButton", "#2D6CDF", "#FFFFFF", "#4A84EA"),
    ]:
        s.configure(
            name,
            background=bg,
            foreground=fg,
            font=S.FB,
            borderwidth=0,
            relief="flat",
            padding=(12, 6),
        )
        s.map(name, background=[("active", ho)])

    for name, bg, fg, ho in [
        ("PrimaryLight.TButton", S.ACC, "#FFFFFF", "#3B8BFA"),
        ("SecondaryLight.TButton", S.SURFACE, S.TXT_D, S.SURFACE_ALT),
        ("GhostLight.TButton", S.APP_BG, S.TXT_D, S.SURFACE_SOFT),
    ]:
        s.configure(
            name,
            background=bg,
            foreground=fg,
            font=S.FB,
            borderwidth=1 if name == "SecondaryLight.TButton" else 0,
            relief="flat",
            padding=(14, 8),
        )
        s.map(name, background=[("active", ho)])

    s.configure("TCheckbutton", background=S.BG2, foreground=S.TXT, font=S.F)
    s.map("TCheckbutton", background=[("active", S.BG2)])

    s.configure("TScrollbar",
        background="#3A5068", troughcolor="#1B2B3A",
        arrowcolor="#7FA8C9", relief="flat", borderwidth=0)
    s.map("TScrollbar",
        background=[("active", "#5580A0"), ("pressed", "#6990B0")])

    s.configure(
        "Treeview",
        background=S.BG2,
        foreground=S.TXT,
        fieldbackground=S.BG2,
        font=S.FS,
        rowheight=24,
        borderwidth=0,
    )
    s.configure("Treeview.Heading", background=S.HDR, foreground=S.TXT, font=S.FB)
    s.map("Treeview", background=[("selected", S.ACC_SOFT)], foreground=[("selected", S.TXT)])

    s.configure("TPanedwindow", background=S.SEP)
    s.configure("TNotebook", background=S.BG, borderwidth=0, tabmargins=(0, 0, 0, 0))
    s.configure("TNotebook.Tab", background=S.BG3, foreground=S.SUB, padding=(12, 8), borderwidth=0)
    s.map(
        "TNotebook.Tab",
        background=[("selected", S.BG2), ("active", S.SURFACE_ALT)],
        foreground=[("selected", S.TXT), ("active", S.TXT)],
    )


def _solid_entry(parent, textvariable=None, width=None, readonly=False):
    e = tk.Entry(
        parent,
        textvariable=textvariable,
        width=width,
        bg="#FFFFFF",
        fg=S.TXT,
        font=S.F,
        insertbackground=S.TXT,
        relief="solid",
        bd=1,
        highlightthickness=1,
        highlightbackground="#C9CED6",
        highlightcolor=S.ACC,
        readonlybackground="#FFFFFF",
    )
    if readonly:
        e.configure(state="readonly")
    return e


def _save_example_excel(file_path, sheet_name, headers, sample_rows=None):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(headers)

    for row in (sample_rows or []):
        ws.append(row)

    for i, header in enumerate(headers, start=1):
        ws.cell(1, i).font = Font(bold=True)
        ws.column_dimensions[get_column_letter(i)].width = max(16, len(str(header)) + 4)

    wb.save(file_path)


class AppUIHelpersMixin:
    """
    KKLApp içinde kullanılan ortak UI yardımcılarını tek yerde toplar.

    Kullanım:
        class KKLApp(AppUIHelpersMixin, tk.Tk):
            ...
    """

    def _ui_page_shell(self, title, description):
        page = ttk.Frame(self.sag, style="App.TFrame")
        self._ui_page_header(page, title, description).pack(fill="x", pady=(0, S.SPACE_4))

        body = tk.Frame(page, bg=S.APP_BG)
        body.pack(fill="both", expand=True)
        return page, body

    def _ui_page_header(self, parent, title, description=""):
        wrap = tk.Frame(parent, bg=S.APP_BG)
        ttk.Label(wrap, text=title, style="PageTitle.TLabel").pack(anchor="w")
        if description:
            ttk.Label(wrap, text=description, style="PageDesc.TLabel").pack(anchor="w", pady=(3, 0))
        return wrap

    def _ui_form_section(self, parent, title=None):
        card = tk.Frame(
            parent,
            bg=S.SURFACE,
            bd=1,
            relief="solid",
            highlightthickness=0,
            padx=16,
            pady=14,
        )
        if title:
            tk.Label(
                card,
                text=title,
                bg=S.SURFACE,
                fg=S.TXT_D,
                font=S.SECTION_TITLE,
            ).pack(anchor="w", pady=(0, 10))
        return card

    def _ui_field_row(self, parent, label, variable, button_text=None, button_cmd=None, read_only=False):
        wrap = tk.Frame(parent, bg=S.SURFACE)

        tk.Label(
            wrap,
            text=label,
            bg=S.SURFACE,
            fg=S.SUB_D,
            font=S.LABEL_SM,
        ).pack(anchor="w", pady=(0, 4))

        row = tk.Frame(wrap, bg=S.SURFACE)
        row.pack(fill="x")

        ent = tk.Entry(
            row,
            textvariable=variable,
            bg=S.ENT_L,
            fg=S.TXT_L,
            font=S.F,
            insertbackground=S.TXT_L,
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=S.BORDER,
            highlightcolor=S.ACC,
            readonlybackground=S.ENT_L,
            disabledforeground=S.TXT_L,
            state="readonly" if read_only else "normal",
        )
        ent.pack(side="left", fill="x", expand=True, ipady=7, ipadx=6)

        if button_text and button_cmd:
            ttk.Button(
                row,
                text=button_text,
                style="SecondaryLight.TButton",
                command=button_cmd,
            ).pack(side="left", padx=(8, 0))

        return wrap, ent

    def _ui_list_panel(self, parent, title=None):
        card = tk.Frame(parent, bg=S.SURFACE, bd=1, relief="solid", highlightthickness=0)
        if title:
            tk.Label(
                card,
                text=title,
                bg=S.SURFACE,
                fg=S.TXT_D,
                font=S.SECTION_TITLE,
                padx=14,
                pady=10,
            ).pack(anchor="w")

        body = tk.Frame(card, bg=S.SURFACE)
        body.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        return card, body

    def _ui_status_pill(self, parent, text, tone="default"):
        tone_map = {
            "default": (S.SURFACE_ALT, S.SUB_D),
            "accent": (S.ACC_SOFT, S.ACC2),
            "ok": (S.OK_SOFT, S.OK),
            "warn": (S.WARN_SOFT, S.WARN),
        }
        bg, fg = tone_map.get(tone, tone_map["default"])
        return tk.Label(
            parent,
            text=text,
            bg=bg,
            fg=fg,
            font=("Segoe UI", 7, "bold"),
            padx=8,
            pady=3,
        )

    def _ui_empty_state(self, parent, text):
        return tk.Label(parent, text=text, bg=S.SURFACE, fg=S.SUB_D, font=S.FS, pady=18)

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

    def _ktd_drop_preview(self, file_path, target_tree=None, status_var=None):
        if not file_path or not os.path.isfile(file_path):
            if status_var is not None:
                status_var.set("Geçersiz dosya yolu.")
            return

        try:
            xls = pd.ExcelFile(file_path)
            sheet_names = xls.sheet_names
            tahminler = {x.get("sheet_name", ""): x for x in ktd_tum_sheetler_tara(file_path)}

            toplam_kuyruk = 0
            toplam_satir = 0
            rows = []

            for sn in sheet_names:
                try:
                    kuyruklar, parcalar, _ = ktd_sistem_oku(file_path, sn)
                    kuyruk_sayisi = len(kuyruklar)
                    satir_sayisi = len(parcalar)
                except Exception:
                    kuyruk_sayisi = 0
                    satir_sayisi = 0

                toplam_kuyruk += kuyruk_sayisi
                toplam_satir += satir_sayisi

                item = tahminler.get(sn, {})
                rows.append(
                    (
                        sn,
                        item.get("tahmin_platform", ""),
                        item.get("tahmin_sistem", ""),
                        satir_sayisi,
                        kuyruk_sayisi,
                    )
                )

            if target_tree is not None:
                for iid in target_tree.get_children():
                    target_tree.delete(iid)
                for vals in rows:
                    target_tree.insert("", "end", values=vals)

            if status_var is not None:
                status_var.set(
                    f"{len(sheet_names)} sheet okundu. "
                    f"{toplam_satir} satır ürün ve {toplam_kuyruk} kuyruk numarası tespit edildi."
                )
        except Exception as e:
            if target_tree is not None:
                for iid in target_tree.get_children():
                    target_tree.delete(iid)
            if status_var is not None:
                status_var.set(f"Önizleme hatası: {e}")

    def _bind_excel_drop_with_preview(self, widget, path_var, preview_tree=None, status_var=None):
        dnd_files = globals().get("DND_FILES")
        if not dnd_files or not hasattr(widget, "drop_target_register"):
            return

        def _handle_drop(event):
            data = str(event.data).strip()
            if data.startswith("{") and data.endswith("}"):
                data = data[1:-1]
            path_var.set(data)
            self._ktd_drop_preview(data, target_tree=preview_tree, status_var=status_var)

        try:
            widget.drop_target_register(dnd_files)
            widget.dnd_bind("<<Drop>>", _handle_drop)
        except Exception:
            pass
class RoundScrollbar(tk.Canvas):
    """
    Pill (elips) şeklinde özel scrollbar.
    ttk.Scrollbar ile aynı arayüzü destekler: set() ve yview/xview bağlantısı.
    """
    TRACK_BG   = "#D0DCE8"
    THUMB_IDLE = "#5A82A0"
    THUMB_HOV  = "#3A6080"
    THUMB_ACT  = "#2A5070"
    WIDTH      = 8   # dikey için genişlik, yatay için yükseklik

    def __init__(self, parent, orient="vertical", command=None, **kw):
        self._orient  = orient
        self._command = command
        self._hover   = False
        self._drag_start = None
        self._thumb_start = None

        if orient == "vertical":
            kw.setdefault("width",  self.WIDTH + 4)
            kw.setdefault("cursor", "arrow")
        else:
            kw.setdefault("height", self.WIDTH + 4)
            kw.setdefault("cursor", "arrow")

        kw.setdefault("highlightthickness", 0)
        kw.setdefault("bd", 0)
        # bg parent'tan al, fallback
        if "bg" not in kw:
            try:
                kw["bg"] = parent.cget("bg")
            except Exception:
                kw["bg"] = "#EEF3F8"

        super().__init__(parent, **kw)

        self._pos = (0.0, 1.0)   # (first, last)
        self._track_id = None
        self._thumb_id = None

        self.bind("<Configure>",        self._redraw)
        self.bind("<ButtonPress-1>",    self._on_press)
        self.bind("<B1-Motion>",        self._on_drag)
        self.bind("<ButtonRelease-1>",  self._on_release)
        self.bind("<Enter>",            self._on_enter)
        self.bind("<Leave>",            self._on_leave)
        self.bind("<MouseWheel>",       self._on_wheel)

    # ── ttk.Scrollbar uyumlu API ──────────────────────────
    def set(self, first, last):
        self._pos = (float(first), float(last))
        self._redraw()

    def config(self, **kw):
        if "command" in kw:
            self._command = kw.pop("command")
        super().config(**kw)

    configure = config

    # ── Çizim ────────────────────────────────────────────
    def _redraw(self, _e=None):
        self.delete("all")
        W = self.winfo_width()
        H = self.winfo_height()
        if W < 2 or H < 2:
            return
        is_v = self._orient == "vertical"

        # İz (track) — tam uzunlukta ince yuvarlak dikdörtgen
        pad = 2
        r   = self.WIDTH // 2
        if is_v:
            tx1, ty1, tx2, ty2 = W//2 - r, pad, W//2 + r, H - pad
        else:
            tx1, ty1, tx2, ty2 = pad, H//2 - r, W - pad, H//2 + r
        self._round_rect(tx1, ty1, tx2, ty2, r, fill=self.TRACK_BG, outline="")

        # Thumb
        first, last = self._pos
        if last - first >= 1.0:
            return  # tüm içerik görünüyor, thumb gizle

        thumb_clr = self.THUMB_ACT if self._drag_start else (
                    self.THUMB_HOV if self._hover else self.THUMB_IDLE)

        if is_v:
            track_len = H - 2 * pad
            t1 = pad + first * track_len
            t2 = pad + last  * track_len
            t1 = max(t1, pad); t2 = min(t2, H - pad)
            if t2 - t1 < self.WIDTH:
                t2 = t1 + self.WIDTH
            self._round_rect(tx1, t1, tx2, t2, r, fill=thumb_clr, outline="")
        else:
            track_len = W - 2 * pad
            t1 = pad + first * track_len
            t2 = pad + last  * track_len
            t1 = max(t1, pad); t2 = min(t2, W - pad)
            if t2 - t1 < self.WIDTH:
                t2 = t1 + self.WIDTH
            self._round_rect(t1, ty1, t2, ty2, r, fill=thumb_clr, outline="")

    def _round_rect(self, x1, y1, x2, y2, r, **kw):
        r = min(r, (x2 - x1) // 2, (y2 - y1) // 2)
        self.create_arc(x1, y1, x1+2*r, y1+2*r, start=90,  extent=90,  style="pieslice", **kw)
        self.create_arc(x2-2*r, y1, x2, y1+2*r, start=0,   extent=90,  style="pieslice", **kw)
        self.create_arc(x1, y2-2*r, x1+2*r, y2, start=180, extent=90,  style="pieslice", **kw)
        self.create_arc(x2-2*r, y2-2*r, x2, y2, start=270, extent=90,  style="pieslice", **kw)
        self.create_rectangle(x1+r, y1, x2-r, y2, **kw)
        self.create_rectangle(x1, y1+r, x2, y2-r, **kw)

    # ── Etkileşim ─────────────────────────────────────────
    def _thumb_bounds(self):
        W, H = self.winfo_width(), self.winfo_height()
        pad = 2
        first, last = self._pos
        is_v = self._orient == "vertical"
        if is_v:
            track_len = H - 2 * pad
            t1 = pad + first * track_len
            t2 = pad + last  * track_len
            return t1, t2, track_len
        else:
            track_len = W - 2 * pad
            t1 = pad + first * track_len
            t2 = pad + last  * track_len
            return t1, t2, track_len

    def _on_press(self, e):
        coord = e.y if self._orient == "vertical" else e.x
        t1, t2, track_len = self._thumb_bounds()
        if t1 <= coord <= t2:
            self._drag_start   = coord
            self._thumb_start  = self._pos[0]
        else:
            # Track tıklama — sayfa atla
            if self._command:
                if coord < t1:
                    self._command("scroll", -1, "pages")
                else:
                    self._command("scroll",  1, "pages")
        self._redraw()

    def _on_drag(self, e):
        if self._drag_start is None:
            return
        coord = e.y if self._orient == "vertical" else e.x
        _, _, track_len = self._thumb_bounds()
        if track_len <= 0:
            return
        delta  = (coord - self._drag_start) / track_len
        new_first = max(0.0, min(1.0 - (self._pos[1] - self._pos[0]), self._thumb_start + delta))
        if self._command:
            self._command("moveto", new_first)

    def _on_release(self, e):
        self._drag_start  = None
        self._thumb_start = None
        self._redraw()

    def _on_enter(self, e):
        self._hover = True;  self._redraw()

    def _on_leave(self, e):
        self._hover = False; self._redraw()

    def _on_wheel(self, e):
        if self._command:
            self._command("scroll", -1 if e.delta > 0 else 1, "units")
