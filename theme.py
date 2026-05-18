import tkinter as tk
from tkinter import ttk
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


class S:
    BG    = "#EEF3F8"
    BG2   = "#FFFFFF"
    BG3   = "#F7FAFD"
    ACC   = "#2A74F5"
    ACC2  = "#1858C8"
    OK    = "#2E8B57"
    WARN  = "#C98400"
    ERR   = "#D94A4A"
    TXT   = "#1A2A3A"
    SUB   = "#66778C"
    ENT   = "#F7FAFD"
    ENT_L = "#FFFFFF"
    TXT_L = "#1A2A3A"
    ROW_A = "#FFFFFF"
    ROW_B = "#F9FBFD"
    HDR   = "#F7FAFD"
    SEP   = "#D7E0EA"
    BH    = "#5691FA"
    F     = ("Segoe UI", 9)
    FB    = ("Segoe UI", 9, "bold")
    FL    = ("Segoe UI", 12, "bold")
    FS    = ("Segoe UI", 8)
    FM    = ("Consolas", 9)
    FT    = ("Segoe UI", 8)   # Tablo içi font
    # [YENİ UI] Açık yüzey ve modern yerleşim token'ları
    APP_BG       = "#EEF3F8"
    SURFACE      = "#FFFFFF"
    SURFACE_ALT  = "#F7FAFD"
    SURFACE_SOFT = "#EAF0F7"
    TXT_D        = "#1A2A3A"
    SUB_D        = "#66778C"
    BORDER       = "#D7E0EA"
    ACC_SOFT     = "#E7F0FE"
    OK_SOFT      = "#E8F5EC"
    WARN_SOFT    = "#FFF4E5"
    ERR_SOFT     = "#FDECEC"
    NAV_BG       = "#122033"
    NAV_SURFACE  = "#1B2D45"
    SPACE_1      = 6
    SPACE_2      = 10
    SPACE_3      = 14
    SPACE_4      = 18
    SPACE_5      = 24
    RADIUS       = 18
    CARD_PAD_X   = 18
    CARD_PAD_Y   = 16
    PAGE_TITLE   = ("Segoe UI", 22, "bold")
    SECTION_TITLE = ("Segoe UI", 11, "bold")
    LABEL_SM     = ("Segoe UI", 8, "bold")
    VALUE_LG     = ("Segoe UI", 16, "bold")
    EYEBROW      = ("Segoe UI", 7, "bold")
    BTN_MD       = ("Segoe UI", 9, "bold")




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
    s.configure("PageDesc.TLabel", background=S.APP_BG, foreground=S.SUB_D, font=("Segoe UI", 10))
    s.configure("SectionTitle.TLabel", background=S.SURFACE, foreground=S.TXT_D, font=S.SECTION_TITLE)
    s.configure("SectionDesc.TLabel", background=S.SURFACE, foreground=S.SUB_D, font=S.FS)
    s.configure("MetricTitle.TLabel", background=S.SURFACE, foreground=S.SUB_D, font=S.LABEL_SM)
    s.configure("MetricValue.TLabel", background=S.SURFACE, foreground=S.TXT_D, font=S.VALUE_LG)

    s.configure("TEntry",
        fieldbackground=S.ENT_L, foreground=S.TXT_L,
        font=("Segoe UI", 10), insertcolor=S.TXT_L,
        borderwidth=0, relief="flat", padding=8)
    s.configure("TCombobox",
        fieldbackground=S.ENT_L, foreground=S.TXT_L,
        background=S.ENT_L, font=("Segoe UI", 10), arrowcolor=S.ACC)
    s.map("TCombobox",
        fieldbackground=[("readonly", S.ENT_L)],
        foreground=[("readonly", S.TXT_L)])

    for name, bg, fg, ho in [
        ("Accent.TButton",  S.ACC,     "#FFFFFF", S.BH),
        ("Success.TButton", S.OK,      "#FFFFFF", "#49A56E"),
        ("Flat.TButton",    S.BG2,     S.TXT,     S.BG3),
        ("Danger.TButton",  "#C63C3C", "#FFFFFF", "#E35A5A"),
        ("Tag.TButton",     S.BG3,     S.TXT,     "#EAF0F7"),
        ("Info.TButton",    "#2D6CDF", "#FFFFFF", "#4A84EA"),
    ]:
        s.configure(name, background=bg, foreground=fg,
                    font=S.BTN_MD, borderwidth=0, relief="flat", padding=(14, 9))
        s.map(name, background=[("active", ho)])

    for name, bg, fg, ho in [
        ("PrimaryLight.TButton",   S.ACC,        "#FFFFFF", "#3B8BFA"),
        ("SecondaryLight.TButton", S.SURFACE,    S.TXT_D,   S.SURFACE_ALT),
        ("GhostLight.TButton",     S.APP_BG,     S.TXT_D,   S.SURFACE_SOFT),
    ]:
        s.configure(name, background=bg, foreground=fg,
                    font=S.BTN_MD, borderwidth=1 if name == "SecondaryLight.TButton" else 0,
                    relief="flat", padding=(16, 10))
        s.map(name, background=[("active", ho)])

    s.configure("TCheckbutton", background=S.BG2, foreground=S.TXT, font=S.F)
    s.map("TCheckbutton", background=[("active", S.BG2)])

    # Scrollbar — modern stil
    s.configure("TScrollbar",
        background="#3A5068", troughcolor="#1B2B3A",
        arrowcolor="#7FA8C9", relief="flat", borderwidth=0)
    s.map("TScrollbar",
        background=[("active", "#5580A0"), ("pressed", "#6990B0")])
    try:
        s.layout("Vertical.Light.TScrollbar",
                 s.layout("Vertical.TScrollbar"))
        s.layout("Horizontal.Light.TScrollbar",
                 s.layout("Horizontal.TScrollbar"))
        s.configure("Vertical.Light.TScrollbar",
            background="#7A9EBA", troughcolor="#C8D8E8",
            arrowcolor="#4A6A84", relief="flat", borderwidth=0)
        s.map("Vertical.Light.TScrollbar",
            background=[("active", "#90B4CC"), ("pressed", "#A0C0D8")])
        s.configure("Horizontal.Light.TScrollbar",
            background="#7A9EBA", troughcolor="#C8D8E8",
            arrowcolor="#4A6A84", relief="flat", borderwidth=0)
        s.map("Horizontal.Light.TScrollbar",
            background=[("active", "#90B4CC"), ("pressed", "#A0C0D8")])
    except Exception:
        pass

    s.configure("Treeview",
        background=S.BG2, foreground=S.TXT,
        fieldbackground=S.BG2, font=S.FS, rowheight=30, borderwidth=0)
    s.configure("Treeview.Heading",
        background=S.HDR, foreground=S.SUB_D, font=("Segoe UI", 8, "bold"), padding=(6, 8))
    s.map("Treeview", background=[("selected", S.ACC_SOFT)], foreground=[("selected", S.TXT)])

    s.configure("TPanedwindow", background=S.SEP)
    s.configure("TNotebook", background=S.BG, borderwidth=0, tabmargins=(0, 0, 0, 0))
    s.configure("TNotebook.Tab", background=S.BG, foreground=S.SUB_D, padding=(14, 10), borderwidth=0, font=("Segoe UI", 9))
    s.map("TNotebook.Tab",
          background=[("selected", S.BG), ("active", S.BG)],
          foreground=[("selected", S.ACC2), ("active", S.TXT_D)])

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


# ════════════════════════════════════════════════════════
#  ANA UYGULAMA
# ════════════════════════════════════════════════════════



def _ttk_stil():
    s = ttk.Style()
    s.theme_use("clam")
    for name, bg in [("TFrame", S.BG), ("Card.TFrame", S.BG2)]:
        s.configure(name, background=bg)

    s.configure("TLabel",       background=S.BG,  foreground=S.TXT, font=S.F)
    s.configure("Card.TLabel",  background=S.BG2, foreground=S.TXT, font=S.F)
    s.configure("Sub.TLabel",   background=S.BG2, foreground=S.SUB, font=S.FS)
    s.configure("Title.TLabel", background=S.BG,  foreground=S.TXT, font=S.FL)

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
        ("Accent.TButton",  S.ACC,     "#FFFFFF", S.BH),
        ("Success.TButton", S.OK,      "#FFFFFF", "#49A56E"),
        ("Flat.TButton",    S.BG2,     S.TXT,     S.BG3),
        ("Danger.TButton",  "#C63C3C", "#FFFFFF", "#E35A5A"),
        ("Tag.TButton",     S.BG3,     S.TXT,     "#EAF0F7"),
        ("Info.TButton",    "#2D6CDF", "#FFFFFF", "#4A84EA"),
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
        ("PrimaryLight.TButton",   S.ACC,        "#FFFFFF", "#3B8BFA"),
        ("SecondaryLight.TButton", S.SURFACE,    S.TXT_D,   S.SURFACE_ALT),
        ("GhostLight.TButton",     S.APP_BG,     S.TXT_D,   S.SURFACE_SOFT),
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

    # İkincil (açık) scrollbar — layout klonla, sonra özelleştir
    try:
        s.layout("Vertical.Light.TScrollbar",
                 s.layout("Vertical.TScrollbar"))
        s.layout("Horizontal.Light.TScrollbar",
                 s.layout("Horizontal.TScrollbar"))
        s.configure("Vertical.Light.TScrollbar",
            background="#7A9EBA", troughcolor="#C8D8E8",
            arrowcolor="#4A6A84", relief="flat", borderwidth=0)
        s.map("Vertical.Light.TScrollbar",
            background=[("active", "#90B4CC"), ("pressed", "#A0C0D8")])
        s.configure("Horizontal.Light.TScrollbar",
            background="#7A9EBA", troughcolor="#C8D8E8",
            arrowcolor="#4A6A84", relief="flat", borderwidth=0)
        s.map("Horizontal.Light.TScrollbar",
            background=[("active", "#90B4CC"), ("pressed", "#A0C0D8")])
    except Exception:
        pass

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
