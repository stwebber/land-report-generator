# -*- coding: utf-8 -*-
"""
地政報表產製系統 (桌面版)
支援三個標準公文/表格報表：
1. 地政規費退還申請書 (14 欄標準表格)
2. 改期複丈簽呈 (標準公文簽呈 ss0005)
3. 南投縣草屯地政事務所溢繳地政規費退還簽辦單 (10 欄標準表格)
具備即時預覽、自動試算（金額與中文大寫）、草土/草建快捷切換、一鍵產製 Word (.docx) 功能。
"""
import os
import sys
import datetime
import threading
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from tkinter import font as tkfont

try:
    import customtkinter as ctk
except ImportError:  # 缺套件時給清楚提示，不要閃退看不懂
    _root = tk.Tk()
    _root.withdraw()
    messagebox.showerror(
        "缺少套件",
        "缺少 customtkinter 套件，無法開啟現代化介面。\n"
        "請關閉後重新雙擊 start.bat（會自動安裝），\n"
        "或手動執行：pip install customtkinter",
    )
    raise SystemExit(1)
import json
import re
import doc_generator
import updater
from version import DISPLAY_VERSION

if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 啟動時即刻於背景清除上次更新遺留的暫存檔（*.exe.old / *.exe.new）
updater.cleanup_update_files(BASE_DIR)

OUTPUT_DIR = os.path.join(BASE_DIR, "output")
CONFIG_FILE = os.path.join(BASE_DIR, "app_config.json")
SETTINGS_FILE = os.path.join(BASE_DIR, "settings.json")  # 外觀設定（與出納表單程式相同格式）

# ---- 外觀設定（比照出納憑證黏存單程式：深色/淺色、主色、字體大小，存 settings.json）----
FONT_NAME = "Microsoft JhengHei"  # 微軟正黑體
ACCENTS = {
    "藍色": ("#2563eb", "#1d4ed8"),
    "綠色": ("#059669", "#047857"),
    "紫色": ("#7c3aed", "#6d28d9"),
    "橘色": ("#ea580c", "#c2410c"),
    "灰色": ("#475569", "#334155"),
}
MODES = {"淺色": "light", "深色": "dark", "跟隨系統": "system"}
FONT_SCALES = {"小": 0.9, "標準": 1.0, "大": 1.18}
DEFAULT_APPEARANCE = {"mode": "淺色", "accent": "藍色", "font_size": "標準"}
# 淺色比照出納程式（灰底白卡），深色沿用原本黑曜石配色
PALETTES = {
    "light": {"app_bg": "#e8eaed", "surface": "#ffffff", "surface2": "#f2f3f5",
              "section": "#f7f8fa", "border": "#d7dce3", "text": "#1f2937",
              "muted": "#5b6472", "muted2": "#8a93a3", "hover": "#e8ecf1",
              "entry_bg": "#ffffff", "preview_bg": "#ffffff"},
    "dark": {"app_bg": "#11111b", "surface": "#1e1e2e", "surface2": "#181825",
             "section": "#24273a", "border": "#363a4f", "text": "#cad3f5",
             "muted": "#a6adc8", "muted2": "#6c7086", "hover": "#313244",
             "entry_bg": "#181825", "preview_bg": "#11111b"},
}


def load_settings():
    """載入 settings.json（外觀設定），格式與出納表單程式相同。"""
    try:
        with open(SETTINGS_FILE, encoding="utf-8") as f:
            data = json.load(f)
    except Exception:
        data = {}
    appearance = dict(DEFAULT_APPEARANCE)
    appearance.update(data.get("appearance") or {})
    if appearance["mode"] not in MODES:
        appearance["mode"] = DEFAULT_APPEARANCE["mode"]
    if appearance["accent"] not in ACCENTS:
        appearance["accent"] = DEFAULT_APPEARANCE["accent"]
    if appearance["font_size"] not in FONT_SCALES:
        appearance["font_size"] = DEFAULT_APPEARANCE["font_size"]
    data["appearance"] = appearance
    return data


def save_settings(settings):
    try:
        with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(settings, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
os.makedirs(OUTPUT_DIR, exist_ok=True)

def load_app_config():
    """載入應用程式持久化設定 (例如記憶測量員姓名)"""
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

def save_app_config(cfg):
    """儲存應用程式設定"""
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

# 常用地段清單 (草屯轄區)
SECTION_OPTIONS = [
    "新興段", "碧峰段", "草屯段", "炎峰段", "平和段", "富寮段",
    "土城段", "雙冬段", "御史段", "新庄段", "北勢湳段", "坪頂段", "南埔段", "中正段"
]

def get_today_roc():
    """取得今天民國年月日 (西元年 - 1911)"""
    today = datetime.date.today()
    roc_year = today.year - 1911
    return str(roc_year), f"{today.month:02d}", f"{today.day:02d}"

class _PaperPreview:
    """A4 白紙繪圖工具（座標以 794x1123 紙面為基準，比照出納程式縮放）。"""

    def __init__(self, canvas, x0, y0, scale, font_name):
        self.canvas = canvas
        self.x0, self.y0, self.s = x0, y0, scale
        self.font_name = font_name

    def _font(self, size, bold=False):
        # 負數大小=像素；size 以 pt 計，換算 px（96/72）與紙面座標同比例
        return (self.font_name, -max(7, round(size * self.s * 4 / 3)),
                "bold" if bold else "normal")

    def text(self, x, y, value, size=13, bold=False, anchor="center",
             wrap=None, justify="center"):
        self.canvas.create_text(
            self.x0 + x * self.s, self.y0 + y * self.s, text=value,
            font=self._font(size, bold), fill="#111111", anchor=anchor,
            width=(wrap * self.s if wrap else 0), justify=justify)

    def rect(self, x, y, w, h, **kw):
        kw.setdefault("outline", "#111111")
        self.canvas.create_rectangle(self.x0 + x * self.s, self.y0 + y * self.s,
                                     self.x0 + (x + w) * self.s, self.y0 + (y + h) * self.s,
                                     width=max(1, self.s), **kw)

    _font_cache = {}
    _char_w_cache = {}

    def _wrap_lines(self, value, size, bold, max_w):
        """依字寬逐字斷行（中英文混排），回傳行清單（字寬有快取，輸入即時重繪不卡）。"""
        px = -max(7, round(size * self.s * 4 / 3))
        key = (self.font_name, px, bold)
        font = self._font_cache.get(key)
        if font is None:
            font = tkfont.Font(family=self.font_name, size=px,
                               weight="bold" if bold else "normal")
            self._font_cache[key] = font
        limit = max_w * self.s
        lines = []
        for raw in str(value).split("\n"):
            if not raw:
                lines.append("")
                continue
            line, line_w = "", 0
            for ch in raw:
                ck = (key, ch)
                cw = self._char_w_cache.get(ck)
                if cw is None:
                    cw = font.measure(ch)
                    self._char_w_cache[ck] = cw
                if line and line_w + cw > limit:
                    lines.append(line)
                    line = "" if ch == " " else ch
                    line_w = 0 if ch == " " else cw
                else:
                    line += ch
                    line_w += cw
            lines.append(line)
        return lines

    def _fit_size(self, value, size, bold, max_w, max_h):
        """文字放不進格子時自動縮小字體，避免溢出蓋到隔壁欄。"""
        size = float(size)
        while size > 8:
            lines = self._wrap_lines(value, size, bold, max_w)
            if len(lines) * size * 1.55 <= max_h:
                return size, lines
            size -= 0.5
        return size, self._wrap_lines(value, size, bold, max_w)

    def cell(self, x, y, w, h, value, size=12.5, bold=False, align="center",
             valign="center", right_value=None):
        self.rect(x, y, w, h)
        if (value is None or str(value) == "") and not right_value:
            return
        pad = 7
        fit_size, lines = self._fit_size(str(value), size, bold, w - pad * 2, h - 8)
        line_h = fit_size * 1.55
        total_h = len(lines) * line_h
        if valign == "top":
            top = y + 7
        elif valign == "bottom":
            top = y + h - 7 - total_h
        else:
            top = y + (h - total_h) / 2
        for i, line in enumerate(lines):
            cy = top + line_h * (i + 0.5)
            if align == "left":
                self.text(x + pad, cy, line, fit_size, bold, anchor="w", justify="left")
            elif align == "right":
                self.text(x + w - pad, cy, line, fit_size, bold, anchor="e", justify="right")
            else:
                self.text(x + w / 2, cy, line, fit_size, bold, anchor="center")
        if right_value:
            self.text(x + w - pad, y + h / 2, right_value, fit_size, bold,
                      anchor="e", justify="right")

    def table(self, x, y, rows, fill_to=None):
        """rows: [(列高, [(欄寬, 文字, 選項 dict), ...]), ...]，回傳表格底部 y。

        選項可帶 rowspan（垂直合併，照範本 vMerge 繪製，後續列以
        {"skip": True} 佔位）與 skip。fill_to 給定時，列高依原比例
        等比放大使表格底部落在 fill_to，撐滿 A4 紙面不擠在上半部。
        """
        heights = [float(h) for h, _ in rows]
        if fill_to and sum(heights) > 0:
            factor = (fill_to - y) / sum(heights)
            heights = [h * factor for h in heights]
        cy = y
        for i, (_row_h, cells) in enumerate(rows):
            cx = x
            for cell_w, value, opts in cells:
                opts = dict(opts)
                rowspan = int(opts.pop("rowspan", 1))
                if not opts.pop("skip", False):
                    self.cell(cx, cy, cell_w, sum(heights[i:i + rowspan]),
                              value, **opts)
                cx += cell_w
            cy += heights[i]
        return cy

    def paragraph(self, x, y, w, value, size=15, bold=False):
        """公文段落：左對齊逐行繪製，回傳下一段起始 y。"""
        lines = self._wrap_lines(str(value), size, bold, w)
        line_h = size * 1.7
        for i, line in enumerate(lines):
            self.text(x, y + line_h * (i + 0.5), line, size, bold,
                      anchor="w", justify="left")
        return y + len(lines) * line_h


class ReportApp(ctk.CTk):
    def __init__(self):
        self.settings = load_settings()
        appearance = self.settings["appearance"]
        ctk.set_appearance_mode(MODES[appearance["mode"]])
        ctk.set_default_color_theme("blue")
        super().__init__()
        self._resolve_palette()
        self.title("🏛️ 地政公文報表產製系統 - 草屯地政事務所")
        try:
            _ico_base = getattr(sys, "_MEIPASS", BASE_DIR)
            _ico_path = os.path.join(_ico_base, "app_icon.ico")
            if os.path.isfile(_ico_path):
                self.iconbitmap(_ico_path)
        except Exception:
            pass
        self.geometry("1420x880")
        self.minsize(1100, 750)
        self.configure(fg_color=self.P["app_bg"])

        if self._is_dark():
            # 啟用 Windows 10/11 原生深色標題列 (DWM Dark Titlebar)
            self._apply_dark_titlebar(self)

        self._apply_option_defaults()
        self.style = ttk.Style()
        try:
            self.style.theme_use('clam')
        except Exception:
            pass
        self._configure_styles()

        self.last_generated_file = None
        self._save_timer = None
        self.app_config = load_app_config()
        self.init_variables()
        self.create_widgets()
        self._apply_font_scale()
        self.refresh_preview()
        self.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.after(2000, self._start_background_update_check)

    # ---------- 外觀（比照出納表單程式）----------
    @property
    def accent(self):
        return ACCENTS[self.settings["appearance"]["accent"]]

    def _is_dark(self):
        return ctk.get_appearance_mode() == "Dark"

    def _resolve_palette(self):
        self.P = PALETTES["dark" if self._is_dark() else "light"]

    def _font(self, size, bold=False):
        scale = FONT_SCALES[self.settings["appearance"]["font_size"]]
        return ctk.CTkFont(family=FONT_NAME, size=max(10, round(size * scale)),
                           weight="bold" if bold else "normal")

    def _apply_option_defaults(self):
        """tk 元件預設色跟著目前調色盤（表單內大量 tk.Label/Frame 靠這個）。"""
        self.option_add("*Background", self.P["section"])
        self.option_add("*Foreground", self.P["text"])
        self.option_add("*selectBackground", self.accent[0])
        self.option_add("*selectForeground", "#ffffff")
        self.option_add("*insertBackground", self.accent[0])
        self.option_add("*activeBackground", self.P["hover"])
        self.option_add("*activeForeground", self.P["text"])
        self.option_add("*highlightBackground", self.P["section"])
        self.option_add("*highlightColor", self.accent[0])
        self.option_add("*TCombobox*Listbox.background", self.P["surface"])
        self.option_add("*TCombobox*Listbox.foreground", self.P["text"])
        self.option_add("*TCombobox*Listbox.selectBackground", self.accent[0])
        self.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")

    def _apply_appearance(self):
        ctk.set_appearance_mode(MODES[self.settings["appearance"]["mode"]])
        save_settings(self.settings)
        self._resolve_palette()
        self.configure(fg_color=self.P["app_bg"])
        self._apply_option_defaults()
        self._configure_styles()
        # 重建畫面套用主色/深淺色/字體大小，欄位內容（變數）保留
        for child in self.winfo_children():
            child.destroy()
        self.create_widgets()
        self._apply_font_scale()
        self.refresh_preview()

    def _open_appearance_dialog(self):
        dialog = ctk.CTkToplevel(self)
        dialog.title("外觀設定")
        dialog.geometry("360x330")
        dialog.transient(self)
        dialog.grab_set()
        appearance = self.settings["appearance"]

        ctk.CTkLabel(dialog, text="外觀設定", font=self._font(16, bold=True)).pack(
            anchor="w", padx=20, pady=(18, 4))
        ctk.CTkLabel(dialog, text="選了立即套用，下次開啟自動記住。",
                     font=self._font(11), text_color=("gray40", "gray65")).pack(
            anchor="w", padx=20, pady=(0, 12))

        def section(label, options, key):
            ctk.CTkLabel(dialog, text=label, font=self._font(12, bold=True)).pack(
                anchor="w", padx=20, pady=(8, 4))
            seg = ctk.CTkSegmentedButton(
                dialog, values=options, font=self._font(12),
                selected_color=self.accent[0], selected_hover_color=self.accent[1],
                command=lambda value, k=key: self._set_appearance(k, value))
            seg.set(appearance[key])
            seg.pack(anchor="w", padx=20)

        section("主題", list(MODES), "mode")
        section("主色", list(ACCENTS), "accent")
        section("字體大小", list(FONT_SCALES), "font_size")
        ctk.CTkButton(dialog, text="完成", font=self._font(12), width=100,
                      fg_color=self.accent[0], hover_color=self.accent[1],
                      command=dialog.destroy).pack(anchor="e", padx=20, pady=18)

    def _set_appearance(self, key, value):
        self.settings["appearance"][key] = value
        self._apply_appearance()  # 重建畫面會關閉設定視窗，重新開啟讓使用者繼續調整
        self._open_appearance_dialog()

    def _apply_font_scale(self):
        """字體大小設定套用到表單內 tk 元件（CTk 元件已用 _font 縮放，不重複）。"""
        scale = FONT_SCALES[self.settings["appearance"]["font_size"]]
        if scale == 1.0:
            return

        def walk(widget):
            for child in widget.winfo_children():
                if type(child).__module__ != "customtkinter":
                    try:
                        f = tkfont.Font(font=child.cget("font"))
                        size = abs(f.cget("size"))
                        if size:
                            child.configure(font=(f.cget("family"),
                                                  max(8, round(size * scale)),
                                                  f.cget("weight")))
                    except Exception:
                        pass
                walk(child)
        walk(self)

    @staticmethod
    def _apply_dark_titlebar(win):
        """為視窗啟用 Windows 10/11 原生深色標題列 (DWM API)"""
        try:
            import ctypes
            win.update_idletasks()
            hwnd = ctypes.windll.user32.GetParent(win.winfo_id())
            if not hwnd:
                hwnd = win.winfo_id()
            value = ctypes.c_int(2)
            res = ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(value), ctypes.sizeof(value))
            if res != 0:
                ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 19, ctypes.byref(value), ctypes.sizeof(value))
        except Exception:
            pass

    def _configure_styles(self):
        """設定 ttk 外觀樣式（跟著目前深色/淺色調色盤與主色）。"""
        s = self.style
        scale = FONT_SCALES[self.settings["appearance"]["font_size"]]
        fs = max(9, round(10 * scale))
        # TFrame
        s.configure("TFrame", background=self.P["surface"])
        s.configure("Card.TFrame", background=self.P["section"])

        # TLabel
        s.configure("TLabel", background=self.P["section"], foreground=self.P["text"],
                    font=("微軟正黑體", fs))
        s.configure("Header.TLabel", background=self.P["surface"], foreground=self.P["text"],
                    font=("微軟正黑體", fs + 1, "bold"))
        s.configure("Section.TLabel", background=self.P["section"], foreground=self.accent[0],
                    font=("微軟正黑體", fs, "bold"))

        # TLabelframe（表單分區卡片）
        s.configure("TLabelframe", background=self.P["section"], bordercolor=self.P["border"],
                    darkcolor=self.P["border"], lightcolor=self.P["border"])
        s.configure("TLabelframe.Label", background=self.P["section"], foreground=self.accent[0],
                    font=("微軟正黑體", fs, "bold"))

        # TEntry
        s.configure("TEntry", fieldbackground=self.P["entry_bg"], foreground=self.P["text"],
                    insertcolor=self.accent[0], bordercolor=self.P["border"],
                    lightcolor=self.P["border"], darkcolor=self.P["border"],
                    font=("微軟正黑體", fs))
        s.map("TEntry",
              fieldbackground=[("disabled", self.P["section"]), ("readonly", self.P["entry_bg"])],
              foreground=[("disabled", self.P["muted2"])])

        # TCombobox
        s.configure("TCombobox", fieldbackground=self.P["entry_bg"], background=self.P["section"],
                    foreground=self.P["text"], selectbackground=self.accent[0],
                    selectforeground="#ffffff", arrowcolor=self.P["text"],
                    bordercolor=self.P["border"], darkcolor=self.P["border"],
                    lightcolor=self.P["border"], font=("微軟正黑體", fs))
        s.map("TCombobox",
              fieldbackground=[("readonly", self.P["entry_bg"]), ("disabled", self.P["section"])],
              foreground=[("readonly", self.P["text"]), ("disabled", self.P["muted2"])])

        # TCheckbutton & TRadiobutton
        s.configure("TCheckbutton", background=self.P["section"], foreground=self.P["text"],
                    font=("微軟正黑體", fs), focuscolor="")
        s.map("TCheckbutton",
              background=[("active", self.P["section"])],
              foreground=[("active", self.P["text"])])
        s.configure("TRadiobutton", background=self.P["section"], foreground=self.P["text"],
                    font=("微軟正黑體", fs), focuscolor="")
        s.map("TRadiobutton",
              background=[("active", self.P["section"])],
              foreground=[("active", self.P["text"])])

        # TNotebook
        s.configure("TNotebook", background=self.P["surface"], bordercolor=self.P["border"])
        s.configure("TNotebook.Tab", background=self.P["section"], foreground=self.P["muted"],
                    padding=[12, 6], font=("微軟正黑體", fs))
        s.map("TNotebook.Tab",
              background=[("selected", self.accent[0])],
              foreground=[("selected", "#ffffff")])

        # Vertical.TScrollbar
        s.configure("Vertical.TScrollbar", background=self.P["section"],
                    troughcolor=self.P["surface2"], bordercolor=self.P["surface2"],
                    arrowcolor=self.P["text"])

    def init_variables(self):
        """初始化表單綁定變數（支援讀取前次輸入記憶）"""
        y, m, d = get_today_roc()
        cfg = self.app_config or {}
        last_idx = cfg.get("last_template_idx", 0)
        self.current_template_idx = tk.IntVar(value=last_idx)

        saved_f1 = cfg.get("form1", {})
        saved_f2 = cfg.get("form2", {})
        saved_f3 = cfg.get("form3", {})
        saved_f4 = cfg.get("form4", {})

        # -------------------------------------------------------------
        # 範本 1: 地政規費退還申請書 (14 欄表格)
        # -------------------------------------------------------------
        self.f1_agency = tk.StringVar(value=saved_f1.get("agency", "南投縣草屯地政事務所"))
        self.f1_app_y = tk.StringVar(value=saved_f1.get("app_y", ""))
        self.f1_app_m = tk.StringVar(value=saved_f1.get("app_m", ""))
        self.f1_app_d = tk.StringVar(value=saved_f1.get("app_d", ""))
        
        self.f1_reason_type = tk.StringVar(value=saved_f1.get("reason_type", ""))
        self.f1_reason_other_desc = tk.StringVar(value=saved_f1.get("reason_other_desc", ""))
        
        self.f1_case_type_soil = tk.BooleanVar(value=saved_f1.get("case_type_soil", False))
        self.f1_case_rec_y = tk.StringVar(value=saved_f1.get("case_rec_y", ""))
        self.f1_case_rec_m = tk.StringVar(value=saved_f1.get("case_rec_m", ""))
        self.f1_case_rec_d = tk.StringVar(value=saved_f1.get("case_rec_d", ""))
        self.f1_case_no_soil = tk.StringVar(value=saved_f1.get("case_no_soil", ""))
        
        self.f1_case_type_build = tk.BooleanVar(value=saved_f1.get("case_type_build", False))
        self.f1_case_rec_y2 = tk.StringVar(value=saved_f1.get("case_rec_y2", ""))
        self.f1_case_rec_m2 = tk.StringVar(value=saved_f1.get("case_rec_m2", ""))
        self.f1_case_rec_d2 = tk.StringVar(value=saved_f1.get("case_rec_d2", ""))
        self.f1_case_no_build = tk.StringVar(value=saved_f1.get("case_no_build", ""))
        
        self.f1_has_reject_date = tk.BooleanVar(value=saved_f1.get("has_reject_date", False))
        self.f1_reject_y = tk.StringVar(value=saved_f1.get("reject_y", ""))
        self.f1_reject_m = tk.StringVar(value=saved_f1.get("reject_m", ""))
        self.f1_reject_d = tk.StringVar(value=saved_f1.get("reject_d", ""))
        
        self.f1_has_survey_date = tk.BooleanVar(value=saved_f1.get("has_survey_date", False))
        self.f1_survey_y = tk.StringVar(value=saved_f1.get("survey_y", ""))
        self.f1_survey_m = tk.StringVar(value=saved_f1.get("survey_m", ""))
        self.f1_survey_d = tk.StringVar(value=saved_f1.get("survey_d", ""))
        
        self.f1_calc_paid = tk.StringVar(value=saved_f1.get("calc_paid", ""))
        self.f1_calc_deduct = tk.StringVar(value=saved_f1.get("calc_deduct", ""))
        self.f1_total_refund = tk.StringVar(value=saved_f1.get("total_refund", ""))
        
        self.f1_reg_fee = tk.StringVar(value=saved_f1.get("reg_fee", ""))
        self.f1_land_survey_fee = tk.StringVar(value=saved_f1.get("land_survey_fee", ""))
        self.f1_supply_fee = tk.StringVar(value=saved_f1.get("supply_fee", ""))
        self.f1_cert_fee = tk.StringVar(value=saved_f1.get("cert_fee", ""))
        self.f1_build_survey_fee = tk.StringVar(value=saved_f1.get("build_survey_fee", ""))
        self.f1_fine_fee = tk.StringVar(value=saved_f1.get("fine_fee", ""))
        self.f1_other_fee = tk.StringVar(value=saved_f1.get("other_fee", ""))
        
        self.f1_pay_cash = tk.BooleanVar(value=saved_f1.get("pay_cash", False))
        self.f1_pay_check = tk.BooleanVar(value=saved_f1.get("pay_check", False))
        self.f1_check_mail = tk.BooleanVar(value=saved_f1.get("check_mail", False))
        self.f1_check_self = tk.BooleanVar(value=saved_f1.get("check_self", False))
        
        self.f1_doc_receipt = tk.BooleanVar(value=saved_f1.get("doc_receipt", False))
        self.f1_receipt_count = tk.StringVar(value=saved_f1.get("receipt_count", ""))
        self.f1_doc_idcard = tk.BooleanVar(value=saved_f1.get("doc_idcard", False))
        self.f1_idcard_count = tk.StringVar(value=saved_f1.get("idcard_count", ""))
        self.f1_doc_other = tk.BooleanVar(value=saved_f1.get("doc_other", False))
        
        self.f1_app_name = tk.StringVar(value=saved_f1.get("app_name", ""))
        self.f1_app_id = tk.StringVar(value=saved_f1.get("app_id", ""))
        self.f1_app_addr = tk.StringVar(value=saved_f1.get("app_addr", ""))
        self.f1_app_tel = tk.StringVar(value=saved_f1.get("app_tel", ""))
        
        self.f1_agent_name = tk.StringVar(value=saved_f1.get("agent_name", ""))
        self.f1_agent_id = tk.StringVar(value=saved_f1.get("agent_id", ""))
        self.f1_agent_addr = tk.StringVar(value=saved_f1.get("agent_addr", ""))
        self.f1_agent_tel = tk.StringVar(value=saved_f1.get("agent_tel", ""))
        self.f1_delegate_agree = tk.StringVar(value=saved_f1.get("delegate_agree", ""))
        
        self.f1_desc_text = tk.StringVar(value=saved_f1.get("desc_text", ""))
        
        self._updating_fees = False
        self.f1_calc_paid.trace_add("write", self.calculate_f1_refund)
        self.f1_calc_deduct.trace_add("write", self.calculate_f1_refund)
        for v in [self.f1_reg_fee, self.f1_land_survey_fee, self.f1_supply_fee, 
                  self.f1_cert_fee, self.f1_build_survey_fee, self.f1_fine_fee, self.f1_other_fee]:
            v.trace_add("write", self.on_f1_fee_item_changed)
        self.generate_f1_desc()

        # -------------------------------------------------------------
        # 範本 2: 改期複丈簽呈 (ss0005)
        # -------------------------------------------------------------
        self.f2_case_type = tk.StringVar(value=saved_f2.get("case_type", ""))
        self.f2_type_other_desc = tk.StringVar(value=saved_f2.get("type_other_desc", ""))
        
        self.f2_rec_soil = tk.BooleanVar(value=saved_f2.get("rec_soil", False))
        self.f2_rec_build = tk.BooleanVar(value=saved_f2.get("rec_build", False))
        self.f2_rec_label_text = tk.StringVar(value=saved_f2.get("rec_label_text", "日  收件第"))
        
        self.f2_rec_y = tk.StringVar(value=saved_f2.get("rec_y", y))
        self.f2_rec_m = tk.StringVar(value=saved_f2.get("rec_m", m))
        self.f2_rec_d = tk.StringVar(value=saved_f2.get("rec_d", "01"))
        self.f2_rec_no = tk.StringVar(value=saved_f2.get("rec_no", "9876"))
        
        self.f2_sur_y = tk.StringVar(value=saved_f2.get("sur_y", y))
        self.f2_sur_m = tk.StringVar(value=saved_f2.get("sur_m", m))
        self.f2_sur_d = tk.StringVar(value=saved_f2.get("sur_d", d))
        
        self.f2_reason = tk.StringVar(value=saved_f2.get("reason", "rain"))
        self.f2_r_other_desc = tk.StringVar(value=saved_f2.get("r_other_desc", ""))
        
        self.f2_new_y = tk.StringVar(value=saved_f2.get("new_y", ""))
        self.f2_new_m = tk.StringVar(value=saved_f2.get("new_m", ""))
        self.f2_new_d = tk.StringVar(value=saved_f2.get("new_d", ""))
        self.f2_new_period = tk.StringVar(value=saved_f2.get("new_period", ""))
        self.f2_new_hour = tk.StringVar(value=saved_f2.get("new_hour", ""))
        
        self.f2_sign_y = tk.StringVar(value=saved_f2.get("sign_y", y))
        self.f2_sign_m = tk.StringVar(value=saved_f2.get("sign_m", m))
        self.f2_sign_d = tk.StringVar(value=saved_f2.get("sign_d", d))

        # -------------------------------------------------------------
        # 範本 3: 南投縣草屯地政事務所溢繳地政規費退還簽辦單 (10 欄表格)
        # -------------------------------------------------------------
        self.f3_agency = tk.StringVar(value=saved_f3.get("agency", "南投縣草屯地政事務所"))
        self.f3_apply_y = tk.StringVar(value=saved_f3.get("apply_y", ""))
        self.f3_apply_m = tk.StringVar(value=saved_f3.get("apply_m", ""))
        self.f3_apply_d = tk.StringVar(value=saved_f3.get("apply_d", ""))
        self.f3_case_word = tk.StringVar(value=saved_f3.get("case_word", "草土"))
        self.f3_case_no = tk.StringVar(value=saved_f3.get("case_no", ""))
        self.f3_payer = tk.StringVar(value=saved_f3.get("payer", ""))
        self.f3_agent = tk.StringVar(value=saved_f3.get("agent", ""))
        self.f3_sub_agent = tk.StringVar(value=saved_f3.get("sub_agent", ""))
        self.f3_rec_word = tk.StringVar(value=saved_f3.get("rec_word", ""))
        self.f3_rec_no = tk.StringVar(value=saved_f3.get("rec_no", ""))
        
        self.f3_calc_paid = tk.StringVar(value=saved_f3.get("calc_paid", ""))
        self.f3_calc_deduct = tk.StringVar(value=saved_f3.get("calc_deduct", ""))
        
        self.f3_reg_fee = tk.StringVar(value=saved_f3.get("reg_fee", ""))
        self.f3_cert_fee = tk.StringVar(value=saved_f3.get("cert_fee", ""))
        self.f3_reg_fine_fee = tk.StringVar(value=saved_f3.get("reg_fine_fee", ""))
        self.f3_land_survey_fee = tk.StringVar(value=saved_f3.get("land_survey_fee", ""))
        self.f3_build_survey_fee = tk.StringVar(value=saved_f3.get("build_survey_fee", ""))
        self.f3_fine_fee = tk.StringVar(value=saved_f3.get("fine_fee", ""))
        self.f3_other_fee = tk.StringVar(value=saved_f3.get("other_fee", ""))
        self.f3_refund_fee = tk.StringVar(value=saved_f3.get("refund_fee", ""))
        
        self.f3_doc_type_reg = tk.BooleanVar(value=saved_f3.get("doc_type_reg", False))
        self.f3_doc_type_sur = tk.BooleanVar(value=saved_f3.get("doc_type_sur", False))
        self.f3_doc_type_bld = tk.BooleanVar(value=saved_f3.get("doc_type_bld", False))
        self.f3_doc_type_oth = tk.BooleanVar(value=saved_f3.get("doc_type_oth", False))
        self.f3_copy_count = tk.StringVar(value=saved_f3.get("copy_count", ""))
        
        self.f3_pay_cash = tk.BooleanVar(value=saved_f3.get("pay_cash", False))
        self.f3_pay_check = tk.BooleanVar(value=saved_f3.get("pay_check", False))
        self.f3_check_mail = tk.BooleanVar(value=saved_f3.get("check_mail", False))
        self.f3_check_self = tk.BooleanVar(value=saved_f3.get("check_self", False))
        
        self.f3_delegate_agree = tk.StringVar(value=saved_f3.get("delegate_agree", ""))
        self.f3_receiver = tk.StringVar(value=saved_f3.get("receiver", ""))
        self.f3_note = tk.StringVar(value=saved_f3.get("note", ""))
        
        self.f3_notify_by_phone = tk.BooleanVar(value=saved_f3.get("notify_by_phone", False))
        self.f3_notify_by_doc = tk.BooleanVar(value=saved_f3.get("notify_by_doc", False))
        self.f3_notify_person = tk.StringVar(value=saved_f3.get("notify_person", ""))
        self.f3_notify_date = tk.StringVar(value=saved_f3.get("notify_date", ""))

        self._updating_f3_fees = False
        self.f3_calc_paid.trace_add("write", self.calculate_f3_refund)
        self.f3_calc_deduct.trace_add("write", self.calculate_f3_refund)
        for v in [self.f3_reg_fee, self.f3_cert_fee, self.f3_reg_fine_fee,
                  self.f3_land_survey_fee, self.f3_build_survey_fee, self.f3_fine_fee, self.f3_other_fee]:
            v.trace_add("write", self.on_f3_fee_item_changed)

        # -------------------------------------------------------------
        # 表單 4: 派車單 (原始表格精確欄位)
        # -------------------------------------------------------------
        ROSTER_FILE = os.path.join(BASE_DIR, "personnel_roster.json")
        LOCATION_FILE = os.path.join(BASE_DIR, "locations.json")
        self._roster_file = ROSTER_FILE
        self._location_file = LOCATION_FILE

        self.f4_title = tk.StringVar(value=saved_f4.get("title", "南投縣草屯地政事務所"))
        self.f4_year = tk.StringVar(value=saved_f4.get("year", y))
        self.f4_month = tk.StringVar(value=saved_f4.get("month", m))
        self.f4_day = tk.StringVar(value=saved_f4.get("day", d))
        self.f4_section = tk.StringVar(value=saved_f4.get("section", "第二課"))
        self.f4_job_title = tk.StringVar(value=saved_f4.get("job_title", "測量員"))
        self.f4_applicant = tk.StringVar(value=saved_f4.get("applicant", ""))      # 申請人姓名 (預設空白或前次輸入)
        self.f4_driver = tk.StringVar(value=saved_f4.get("driver", ""))            # 司機姓名 (預設空白或前次輸入)
        self.f4_license_no = tk.StringVar(value=saved_f4.get("license_no", ""))    # 駕照號碼 (預設空白或前次輸入)
        self.f4_passengers = tk.StringVar(value=saved_f4.get("passengers", ""))    # 共同用車人員 (預設空白或前次輸入)
        self.f4_depart_time = tk.StringVar(value=saved_f4.get("depart_time", "08:00"))  # 出發時間預設 08:00
        self.f4_return_time = tk.StringVar(value=saved_f4.get("return_time", "17:00"))  # 回程時間預設 17:00
        loc_init = saved_f4.get("location", "")
        self.f4_location = tk.StringVar(value=loc_init)
        self.f4_purpose = tk.StringVar(value=saved_f4.get("purpose", ""))
        self.f4_recent_purposes = saved_f4.get("recent_purposes", [])
        if not isinstance(self.f4_recent_purposes, list):
            self.f4_recent_purposes = []
        if not self.f4_recent_purposes and self.f4_purpose.get().strip():
            self.f4_recent_purposes = [self.f4_purpose.get().strip()]
        dr_init = saved_f4.get("depart_route", "")
        if not dr_init and loc_init:
            parts = [p.strip() for p in re.split(r'[,，、\s]+', loc_init) if p.strip()]
            if parts:
                dr_init = f"草屯>{'>'.join(parts)}"
        rr_init = saved_f4.get("return_route", "")
        if not rr_init and loc_init:
            parts = [p.strip() for p in re.split(r'[,，、\s]+', loc_init) if p.strip()]
            if parts:
                rr_init = f"{'>'.join(reversed(parts))}>草屯"
        self.f4_depart_route = tk.StringVar(value=dr_init)
        self.f4_return_route = tk.StringVar(value=rr_init)
        self.f4_start_mileage = tk.StringVar(value=saved_f4.get("start_mileage", ""))  # 起點里程
        self.f4_end_mileage = tk.StringVar(value=saved_f4.get("end_mileage", ""))      # 迄點里程
        self.f4_mileage = tk.StringVar(value=saved_f4.get("mileage", ""))              # 行駛公里數
        self.f4_fuel_liter = tk.StringVar(value=saved_f4.get("fuel_liter", ""))        # 加油單公升數
        self.f4_note = tk.StringVar(value=saved_f4.get("note", ""))                    # 備註

        # 自動連動：出發路線→返回路線反轉
        self.f4_depart_route.trace_add("write", self._auto_return_route)

        # 人員名單 & 地點清單 & 法院清單（從 JSON 讀取）
        self._roster = self._load_roster()
        self._locations = self._load_locations()
        COURT_FILE = os.path.join(BASE_DIR, "courts.json")
        self._court_file = COURT_FILE
        self._courts = self._load_courts()

        # -------------------------------------------------------------
        # 表單 5: 建物檢查表 (新成屋三維圖資檢查表)
        # -------------------------------------------------------------
        saved_f5 = cfg.get("form5", {})
        self.f5_agency = tk.StringVar(value=saved_f5.get("agency", "南投縣草屯地政事務所"))
        self.f5_year = tk.StringVar(value=saved_f5.get("year", y))
        self.f5_date_y = tk.StringVar(value=saved_f5.get("date_y", y))
        self.f5_date_m = tk.StringVar(value=saved_f5.get("date_m", m))
        self.f5_date_d = tk.StringVar(value=saved_f5.get("date_d", d))
        self.f5_case_y = tk.StringVar(value=saved_f5.get("case_y", y))
        self.f5_case_word = tk.StringVar(value=saved_f5.get("case_word", "草建"))
        self.f5_case_no = tk.StringVar(value=saved_f5.get("case_no", ""))
        self.f5_section = tk.StringVar(value=saved_f5.get("section", "新興段"))
        self.f5_building_count = tk.StringVar(value=saved_f5.get("building_count", "1"))
        self.f5_number_count = tk.StringVar(value=saved_f5.get("number_count", "1"))
        self.f5_has_vector = tk.StringVar(value=saved_f5.get("has_vector", ""))  # ""=未勾選, "yes"=是, "no"=否
        self.f5_draw_date = tk.StringVar(value=saved_f5.get("draw_date", ""))
        self.f5_chk1 = tk.BooleanVar(value=saved_f5.get("chk1", True))
        self.f5_chk2 = tk.BooleanVar(value=saved_f5.get("chk2", True))
        self.f5_chk3 = tk.BooleanVar(value=saved_f5.get("chk3", True))
        self.f5_chk4 = tk.BooleanVar(value=saved_f5.get("chk4", True))
        self.f5_chk5 = tk.BooleanVar(value=saved_f5.get("chk5", True))
        self.f5_bld_no = tk.StringVar(value=saved_f5.get("bld_no", ""))
        self.f5_note = tk.StringVar(value=saved_f5.get("note", ""))

        # -------------------------------------------------------------
        # 表單 6: 囑託事項表（法院／鎮公所調解委員會／自訂機關）
        # -------------------------------------------------------------
        saved_f6 = cfg.get("form6", {})
        self.f6_agency_type = tk.StringVar(value=saved_f6.get("agency_type", "法院"))
        self.f6_court_name = tk.StringVar(value=saved_f6.get("court_name", "臺灣南投地方法院"))
        self.f6_doc_no = tk.StringVar(value=saved_f6.get("doc_no", ""))
        self.f6_county = tk.StringVar(value=saved_f6.get("county", "南投縣"))
        self.f6_town = tk.StringVar(value=saved_f6.get("town", "草屯鎮"))
        self.f6_section = tk.StringVar(value=saved_f6.get("section", "碧峰段"))
        self.f6_sub_section = tk.StringVar(value=saved_f6.get("sub_section", ""))
        self.f6_land_no = tk.StringVar(value=saved_f6.get("land_no", ""))
        self.f6_year = tk.StringVar(value=saved_f6.get("year", y))
        self.f6_month = tk.StringVar(value=saved_f6.get("month", m))
        self.f6_day = tk.StringVar(value=saved_f6.get("day", d))
        self.f6_ampm = tk.StringVar(value=saved_f6.get("ampm", "上午"))
        self.f6_hour = tk.StringVar(value=saved_f6.get("hour", "10"))
        self.f6_minute = tk.StringVar(value=saved_f6.get("minute", "00"))
        self.f6_instructions = tk.StringVar(value=saved_f6.get("instructions", ""))

    def calculate_f1_refund(self, *args):
        """依據 原繳金額 - 扣除已支出費用 = 得退款費用 (退還金額) 進行計算"""
        if getattr(self, '_updating_fees', False):
            return
        self._updating_fees = True
        try:
            paid_str = self.f1_calc_paid.get().strip().replace(',', '')
            deduct_str = self.f1_calc_deduct.get().strip().replace(',', '')
            
            if paid_str.isdigit():
                paid = int(paid_str)
                deduct = int(deduct_str) if deduct_str.isdigit() else 0
                refund = max(0, paid - deduct)
                self.f1_total_refund.set(str(refund))
                
                # 自動同步主科目
                if self.f1_case_type_build.get():
                    self.f1_build_survey_fee.set(str(refund))
                    self.f1_land_survey_fee.set("")
                else:
                    self.f1_land_survey_fee.set(str(refund))
                    self.f1_build_survey_fee.set("")
            else:
                self.f1_total_refund.set("")
                self.f1_land_survey_fee.set("")
                self.f1_build_survey_fee.set("")
                
            self.generate_f1_desc()
        finally:
            self._updating_fees = False
        self.refresh_preview()

    def on_f1_fee_item_changed(self, *args):
        """使用者微調退還種類明細時更新說明"""
        if getattr(self, '_updating_fees', False):
            return
        self.generate_f1_desc()
        self.refresh_preview()

    def calculate_f3_refund(self, *args):
        """依據 原繳金額 - 扣除已支出費用 = 得退款費用 (退還金額) 進行計算並同步主科目"""
        if getattr(self, '_updating_f3_fees', False):
            return
        self._updating_f3_fees = True
        try:
            paid_str = self.f3_calc_paid.get().strip().replace(',', '')
            deduct_str = self.f3_calc_deduct.get().strip().replace(',', '')
            
            if paid_str.isdigit():
                paid = int(paid_str)
                deduct = int(deduct_str) if deduct_str.isdigit() else 0
                refund = max(0, paid - deduct)
                self.f3_refund_fee.set(str(refund))
                
                # 自動同步主科目
                if self.f3_case_word.get() == "草建":
                    self.f3_build_survey_fee.set(str(refund))
                    self.f3_land_survey_fee.set("")
                else:
                    self.f3_land_survey_fee.set(str(refund))
                    self.f3_build_survey_fee.set("")
                self.f3_reg_fee.set("")
                self.f3_cert_fee.set("")
                self.f3_reg_fine_fee.set("")
                self.f3_fine_fee.set("")
                self.f3_other_fee.set("")
            else:
                self.f3_refund_fee.set("")
                self.f3_land_survey_fee.set("")
                self.f3_build_survey_fee.set("")
                self.f3_reg_fee.set("")
                self.f3_cert_fee.set("")
                self.f3_reg_fine_fee.set("")
                self.f3_fine_fee.set("")
                self.f3_other_fee.set("")
        finally:
            self._updating_f3_fees = False
        self.refresh_preview()

    def on_f3_fee_item_changed(self, *args):
        """使用者手動調整各科目金額時自動加總核定退還規費"""
        if getattr(self, '_updating_f3_fees', False):
            return
        total = 0
        has_val = False
        for v in [self.f3_reg_fee, self.f3_cert_fee, self.f3_reg_fine_fee,
                  self.f3_land_survey_fee, self.f3_build_survey_fee, self.f3_fine_fee, self.f3_other_fee]:
            val_str = v.get().strip().replace(',', '')
            if val_str.isdigit():
                total += int(val_str)
                has_val = True
        if has_val:
            self.f3_refund_fee.set(str(total))
        else:
            self.f3_refund_fee.set("")
        self.refresh_preview()

    def generate_f1_desc(self):
        """自動組合退費申請書之法規說明欄文字"""
        is_soil = self.f1_case_type_soil.get()
        is_build = self.f1_case_type_build.get()
        
        if is_soil:
            case_word = "草土"
            case_no = self.f1_case_no_soil.get().strip() or "        "
            rec_y = self.f1_case_rec_y.get().strip() or "   "
            rec_m = self.f1_case_rec_m.get().strip() or "  "
            rec_d = self.f1_case_rec_d.get().strip() or "  "
            case_desc = f"{rec_y} 年 {rec_m} 月 {rec_d} 日{case_word}字第 {case_no} 號"
        elif is_build:
            case_word = "草建"
            case_no = self.f1_case_no_build.get().strip() or "        "
            rec_y = self.f1_case_rec_y2.get().strip() or "   "
            rec_m = self.f1_case_rec_m2.get().strip() or "  "
            rec_d = self.f1_case_rec_d2.get().strip() or "  "
            case_desc = f"{rec_y} 年 {rec_m} 月 {rec_d} 日{case_word}字第 {case_no} 號"
        else:
            case_desc = "   年   月   日草土字第        號"
            
        paid = self.f1_calc_paid.get().strip()
        deduct = self.f1_calc_deduct.get().strip()
        refund = self.f1_total_refund.get().strip()
        
        paid_str = f" {paid} " if paid else "         "
        deduct_str = f" {deduct} " if deduct else "       "
        refund_str = f" {refund} " if refund else "         "
        
        details = []
        for v, n in [(self.f1_reg_fee, "登記費"), (self.f1_land_survey_fee, "土地複丈費"), 
                    (self.f1_supply_fee, "供應費"), (self.f1_cert_fee, "書狀費"), 
                    (self.f1_build_survey_fee, "建物測量費"), (self.f1_fine_fee, "罰鍰"), (self.f1_other_fee, "其他")]:
            if v.get().strip().isdigit() and int(v.get().strip()) > 0:
                details.append(f"{n}{v.get().strip()}元")
        detail_str = f"（{'、'.join(details)}）" if details else ""
        
        desc = (
            f"依據土地複丈費及建築改良物測量費收費標準第8條規定，"
            f"{case_desc}所繳地政規費新臺幣{paid_str}元，"
            f"扣除已支出費用{deduct_str}元，應退還{refund_str}元整{detail_str}。"
        )
        self.f1_desc_text.set(desc)

    def create_widgets(self):
        """建立現代化畫面（比照出納表單程式：主色標題列＋圓角卡片）。"""
        accent, accent_hover = self.accent

        # 1. 頂部主色標題列（白字標題＋白色圓角工具鈕，比照出納程式）
        header_bar = ctk.CTkFrame(self, corner_radius=0, fg_color=accent)
        header_bar.pack(side=tk.TOP, fill=tk.X)
        ctk.CTkLabel(header_bar, text="🏛️ 地政公文報表產製系統",
                     font=self._font(19, bold=True), text_color="white").pack(
            side=tk.LEFT, padx=(20, 8), pady=12)
        ctk.CTkLabel(header_bar, text=f"{DISPLAY_VERSION} 離線穩定版",
                     font=self._font(11), text_color="#dbeafe").pack(
            side=tk.LEFT, pady=(16, 12))

        tools = [
            ("🎨 外觀設定", self._open_appearance_dialog),
            ("🔄 檢查更新", self.check_for_updates),
            ("🧹 清空本表", self.clear_current_form),
            ("📝 帶入範例資料", lambda: self.load_sample_data(self.current_template_idx.get())),
            ("📅 帶入今日日期", self.apply_today_date),
            # 暫時停用手機拍照辨識以大幅瘦身執行檔（mobile_ocr_service.py 保留備份，日後可恢復）
            # ("📱 手機拍照辨識", self.open_mobile_ocr_window),
        ]
        self.btn_update = None
        for text, cmd in tools:
            b = ctk.CTkButton(header_bar, text=text, font=self._font(12), height=34,
                              corner_radius=10, fg_color="white", text_color=accent,
                              hover_color="#e2e8f0", command=cmd)
            b.pack(side=tk.RIGHT, padx=(0, 8), pady=10)
            if cmd == self.check_for_updates:
                self.btn_update = b

        # 2. 表單頁籤列（圓角鈕，選中主色）
        tab_bar_frame = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        tab_bar_frame.pack(side=tk.TOP, fill=tk.X, padx=16, pady=(12, 4))

        self.tab_titles = [
            ("🚗 派車單", 0),
            ("📄 地政規費退還申請書", 1),
            ("📋 溢繳簽辦單", 2),
            ("📅 改期複丈簽呈", 3),
            ("🏢 建物檢查表", 4),
            ("⚖️ 囑託事項表", 5)
        ]

        self.tab_buttons = []
        for text, idx in self.tab_titles:
            btn = ctk.CTkButton(
                tab_bar_frame, text=text, font=self._font(12), height=36,
                corner_radius=10, fg_color=("gray85", "gray30"),
                text_color=("gray15", "gray90"), hover_color=("gray75", "gray40"),
                command=lambda i=idx: self.switch_to_tab(i))
            btn.pack(side=tk.LEFT, padx=3)
            self.tab_buttons.append(btn)

        # 兼容保留 tpl_combo 物件 (防外部或事件調用報錯)
        self.tpl_combo = ttk.Combobox(tab_bar_frame, state="readonly", values=[t[0] for t in self.tab_titles])
        self.tpl_combo.current(self.current_template_idx.get())

        # 3. 主體分割工作區 (PanedWindow)
        paned = tk.PanedWindow(self, orient=tk.HORIZONTAL, sashrelief=tk.FLAT,
                               sashwidth=8, bg=self.P["app_bg"])
        paned.pack(fill=tk.BOTH, expand=True, padx=16, pady=(4, 8))

        # 3.1 左側表單填寫卡片
        left_frame = ctk.CTkFrame(paned, corner_radius=16, fg_color=self.P["surface"])
        paned.add(left_frame, minsize=520, width=600)

        left_header = tk.Frame(left_frame, bg=self.P["surface"], padx=16, pady=8)
        left_header.pack(fill=tk.X)
        self.form_header_lbl = tk.Label(
            left_header, text="📝 欄位資料填寫區",
            font=("微軟正黑體", 11, "bold"), fg=self.accent[0], bg=self.P["surface"])
        self.form_header_lbl.pack(side=tk.LEFT)
        tk.Label(left_header, text="(離線自動記憶上次輸入內容)",
                 font=("微軟正黑體", 9), fg=self.P["muted2"],
                 bg=self.P["surface"]).pack(side=tk.LEFT, padx=8)

        canvas = tk.Canvas(left_frame, bg=self.P["surface"], highlightthickness=0)
        v_scroll = ttk.Scrollbar(left_frame, orient=tk.VERTICAL, command=canvas.yview)
        self.scrollable_form = tk.Frame(canvas, bg=self.P["surface"])

        self.scrollable_form.bind(
            "<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas_window = canvas.create_window((0, 0), window=self.scrollable_form, anchor="nw")

        def on_canvas_configure(event):
            canvas.itemconfig(canvas_window, width=event.width)
        canvas.bind("<Configure>", on_canvas_configure)

        canvas.configure(xscrollcommand=None, yscrollcommand=v_scroll.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(8, 0), pady=(0, 10))
        v_scroll.pack(side=tk.RIGHT, fill=tk.Y, pady=(0, 10))

        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)

        # 3.2 右側即時預覽卡片
        right_frame = ctk.CTkFrame(paned, corner_radius=16, fg_color=self.P["surface"])
        paned.add(right_frame, minsize=460, width=660)

        right_header = tk.Frame(right_frame, bg=self.P["surface"], padx=16, pady=8)
        right_header.pack(fill=tk.X)
        tk.Label(right_header, text="📄 即時預覽（與產出 Word 相同版面）",
                 font=("微軟正黑體", 11, "bold"), fg=self.accent[0],
                 bg=self.P["surface"]).pack(side=tk.LEFT)
        ctk.CTkButton(right_header, text="🔄 立即刷新預覽", font=self._font(11),
                      height=30, corner_radius=9, fg_color=accent,
                      hover_color=accent_hover, command=self.refresh_preview).pack(side=tk.RIGHT)

        preview_container = tk.Frame(right_frame, bg=self.P["surface"], padx=12, pady=6)
        preview_container.pack(fill=tk.BOTH, expand=True)

        # 照表單版面的白紙預覽（比照出納憑證黏存單程式的 Canvas 做法）
        self._preview_resize_job = None
        self.preview_canvas = tk.Canvas(preview_container, highlightthickness=0,
                                        bg="#e8eaed")
        self.preview_canvas.pack(fill=tk.BOTH, expand=True, pady=(0, 8))
        self.preview_canvas.bind("<Configure>", self._on_preview_resize)

        # 4. 底部操作列
        bottom_bar = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        bottom_bar.pack(side=tk.BOTTOM, fill=tk.X, padx=16, pady=(0, 14))

        self.btn_generate = ctk.CTkButton(
            bottom_bar, text="💾 產製 Word 報表 (.docx)", font=self._font(14, bold=True),
            height=44, corner_radius=12, fg_color=accent, hover_color=accent_hover,
            command=self.generate_report)
        self.btn_generate.pack(side=tk.LEFT, padx=(0, 10))

        self.btn_open_file = ctk.CTkButton(
            bottom_bar, text="📑 開啟產出 Word 檔", font=self._font(12, bold=True),
            height=44, corner_radius=12, fg_color=("gray85", "gray30"),
            text_color=("gray15", "gray90"), hover_color=("gray75", "gray40"),
            state="disabled", text_color_disabled=("gray45", "gray60"),
            command=self.open_last_file)
        self.btn_open_file.pack(side=tk.LEFT, padx=5)

        self.btn_open_dir = ctk.CTkButton(
            bottom_bar, text="📂 開啟輸出資料夾", font=self._font(12),
            height=44, corner_radius=12, fg_color=("gray85", "gray30"),
            text_color=("gray15", "gray90"), hover_color=("gray75", "gray40"),
            command=self.open_output_dir)
        self.btn_open_dir.pack(side=tk.LEFT, padx=5)

        self.status_lbl = tk.Label(
            bottom_bar,
            text="✨ 系統就緒。請確認左側欄位後，點擊「產製 Word 報表」。",
            font=("微軟正黑體", 10), fg=self.P["muted"], bg=self.P["app_bg"])
        self.status_lbl.pack(side=tk.RIGHT, padx=10)

        # 5. 延遲建立各表單內容（啟動時只建目前顯示的頁籤，其餘切換時才建立，大幅縮短開啟時間）
        self.form_frames = [None] * 6
        self._form_builders = [
            self.create_form_template_4,   # 派車單 (idx 0)
            self.create_form_template_1,   # 地政規費退還申請書 (idx 1)
            self.create_form_template_3,   # 溢繳地政規費退還簽辦單 (idx 2)
            self.create_form_template_2,   # 改期複丈簽呈 (idx 3)
            self.create_form_template_5,   # 建物檢查表 (idx 4)
            self.create_form_template_6,   # 囑託事項表 (idx 5)
        ]

        self.switch_to_tab(self.current_template_idx.get())
    # =========================================================================
    # 人員名單 & 地點清單 輔助函式
    # =========================================================================
    def _load_roster(self):
        """從 JSON 讀取人員名單"""
        default = {
            "第一課": ["王大明", "李小華"],
            "第二課": ["張志豪", "林美玲"],
            "第三課": ["陳玠穎", "梁崇智", "周朝琴"]
        }
        if os.path.exists(self._roster_file):
            try:
                with open(self._roster_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                # 確保三課都有 key
                for k in ["第一課", "第二課", "第三課"]:
                    if k not in data:
                        data[k] = []
                if not data.get("第一課") and not data.get("第二課") and not data.get("第三課"):
                    data = default
                return data
            except Exception:
                pass
        return default

    def _save_roster(self):
        """儲存人員名單到 JSON"""
        try:
            with open(self._roster_file, "w", encoding="utf-8") as f:
                json.dump(self._roster, f, ensure_ascii=False, indent=2)
        except Exception as e:
            messagebox.showerror("儲存失敗", f"無法儲存名單：{str(e)}")

    def _load_locations(self):
        """從 JSON 讀取地點清單"""
        default = ["南投縣草屯地政事務所", "南投縣埔里地政事務所", "南投縣南投地政事務所", "草屯鎮公所", "南投縣政府"]
        if os.path.exists(self._location_file):
            try:
                with open(self._location_file, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass
        return default

    def _save_locations(self):
        """儲存地點清單到 JSON"""
        try:
            with open(self._location_file, "w", encoding="utf-8") as f:
                json.dump(self._locations, f, ensure_ascii=False, indent=2)
        except Exception as e:
            messagebox.showerror("儲存失敗", f"無法儲存地點：{str(e)}")

    def _auto_return_route(self, *args):
        """出發路線自動產生返回路線（反轉 草屯>地點 → 地點>草屯）"""
        route = self.f4_depart_route.get().strip()
        if not route:
            return
        if ">" in route:
            parts = [p.strip() for p in route.split(">") if p.strip()]
            if len(parts) >= 2:
                self.f4_return_route.set(">".join(reversed(parts)))
        elif "→" in route:
            parts = [p.strip() for p in route.split("→") if p.strip()]
            if len(parts) >= 2:
                self.f4_return_route.set("→".join(reversed(parts)))
        elif "-" in route:
            parts = [p.strip() for p in route.split("-") if p.strip()]
            if len(parts) >= 2:
                self.f4_return_route.set("-".join(reversed(parts)))
        self.refresh_preview()

    def record_recent_purpose(self, p_text):
        """自動記錄近三次出差事由供後續快速選填（保留上次內容並輪轉近三次）"""
        p_text = (p_text or "").strip()
        if not p_text:
            return
        new_list = [p for p in self.f4_recent_purposes if p != p_text]
        new_list.insert(0, p_text)
        self.f4_recent_purposes = new_list[:3]
        self._update_recent_purposes_ui()
        self.save_state()

    def _update_recent_purposes_ui(self):
        """更新事由下拉選單與近三次快速點選按鈕"""
        if hasattr(self, 'f4_purpose_combo'):
            self.f4_purpose_combo['values'] = self.f4_recent_purposes
        if hasattr(self, 'f4_recent_purp_pills_frame'):
            for w in self.f4_recent_purp_pills_frame.winfo_children():
                w.destroy()
            if not self.f4_recent_purposes:
                tk.Label(self.f4_recent_purp_pills_frame, text="（尚無歷史事由，輸入後產製或儲存將自動記錄近三次）",
                         font=("微軟正黑體", 9), fg="#95a5a6").pack(side=tk.LEFT)
            else:
                for idx, p in enumerate(self.f4_recent_purposes):
                    # 顯示前 22 字
                    disp = p if len(p) <= 22 else (p[:21] + "…")
                    btn = tk.Button(self.f4_recent_purp_pills_frame, text=f"📌 {disp}",
                                    font=("微軟正黑體", 9), bg="#eaf2f8", fg="#1b4f72",
                                    relief="groove", padx=6, pady=1, cursor="hand2",
                                    command=lambda text=p: [self.f4_purpose.set(text), self.record_recent_purpose(text), self.refresh_preview()])
                    btn.pack(side=tk.LEFT, padx=3)

    def _rebuild_f4_onpage_locations(self):
        """相容回呼：若地點清單更新"""
        pass

    def find_section_for_person(self, name):
        """依據姓名在人員名冊中搜尋所屬課別（第一課、第二課、第三課），若無則返回 None"""
        if not name:
            return None
        target = str(name).strip()
        for sec in ["第一課", "第二課", "第三課"]:
            members = self._roster.get(sec, [])
            if target in members:
                return sec
        return None

    def auto_update_section_from_person(self, person_name):
        """根據人員姓名自動帶入課別資訊（第幾課）"""
        if not person_name:
            return
        sec = self.find_section_for_person(person_name)
        if sec and sec in ["第一課", "第二課", "第三課"]:
            if self.f4_section.get() != sec:
                self.f4_section.set(sec)
                self.refresh_preview()

    def show_personnel_picker(self, target_var=None, max_count=8, title="選擇共同用車人員（最多8人）"):
        """彈出人員選擇視窗（支援單選或多選，依內容動態呈現視窗大小並填滿視窗，點選人員自動帶入所屬課別）"""
        win = tk.Toplevel(self)
        win.title(title)
        win.grab_set()
        win.resizable(True, True)

        if target_var is None:
            target_var = self.f4_passengers

        # 目前已選
        current_raw = target_var.get().strip()
        current = [n.strip() for n in current_raw.split(",") if n.strip()] if current_raw else []
        selected_vars = {}  # name -> BooleanVar

        sections = ["第一課", "第二課", "第三課"]
        person_sec_map = {}
        for sec in sections:
            for n in self._roster.get(sec, []):
                person_sec_map[n] = sec

        cols = 3
        max_items = max(len(self._roster.get(s, [])) for s in sections)
        if max_items == 0:
            calc_height = 240
            calc_width = 460
        else:
            num_rows = (max_items + cols - 1) // cols
            calc_height = min(520, max(260, 175 + num_rows * 44))
            calc_width = 480
        win.geometry(f"{calc_width}x{calc_height}")

        notebook = ttk.Notebook(win)
        notebook.pack(fill=tk.BOTH, expand=True, padx=8, pady=(8, 4))

        for sec in sections:
            tab = tk.Frame(notebook)
            notebook.add(tab, text=sec)

            canvas = tk.Canvas(tab, highlightthickness=0)
            sb = ttk.Scrollbar(tab, orient=tk.VERTICAL, command=canvas.yview)
            inner = tk.Frame(canvas)

            canvas_window = canvas.create_window((0, 0), window=inner, anchor="nw")
            def _resize_canvas(e, c=canvas, cw=canvas_window):
                c.itemconfig(cw, width=e.width)
            canvas.bind("<Configure>", _resize_canvas)

            inner.bind("<Configure>", lambda e, c=canvas: c.configure(scrollregion=c.bbox("all")))
            canvas.configure(yscrollcommand=sb.set)
            canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            sb.pack(side=tk.RIGHT, fill=tk.Y)

            for c_idx in range(cols):
                inner.columnconfigure(c_idx, weight=1)

            names = self._roster.get(sec, [])
            if not names:
                f_empty = tk.Frame(inner, padx=12, pady=20)
                f_empty.pack(fill=tk.BOTH, expand=True)
                tk.Label(f_empty, text=f"（{sec}人員名冊目前為空白）", fg="#7f8c8d", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=5)
                tk.Button(f_empty, text="➕ 前往新增/匯入名冊", font=("微軟正黑體", 9, "bold"), bg="#3498db", fg="white", relief="flat",
                          padx=8, pady=3,
                          command=lambda: [win.destroy(), self.show_roster_manager()]).pack(side=tk.LEFT, padx=10)
            else:
                for idx, name in enumerate(names):
                    r_idx, c_idx = divmod(idx, cols)
                    var = tk.BooleanVar(value=(name in current))
                    selected_vars[name] = var

                    f_card = tk.Frame(inner, bg="#ffffff", relief="groove", bd=1)
                    f_card.grid(row=r_idx, column=c_idx, padx=4, pady=4, sticky="nsew")

                    cb = ttk.Checkbutton(f_card, text=f" {name}", variable=var)
                    cb.pack(fill=tk.BOTH, expand=True, padx=6, pady=5)

        # 預設選取當前表單所選之課別
        cur_sec_form = self.f4_section.get()
        for idx, sec in enumerate(sections):
            if sec == cur_sec_form:
                notebook.select(idx)
                break

        # 單選模式時互斥，且點選人員時即時自動帶入該員所屬課別資訊
        if max_count == 1:
            def _bind_single(n):
                def _on_check(*args):
                    if selected_vars[n].get():
                        for k, v in selected_vars.items():
                            if k != n:
                                v.set(False)
                        # 自動連動課別
                        sec_found = person_sec_map.get(n) or self.find_section_for_person(n)
                        if sec_found:
                            self.f4_section.set(sec_found)
                return _on_check
            for n in selected_vars:
                selected_vars[n].trace_add("write", _bind_single(n))

        # 底部資訊與按鈕
        bottom_frame = tk.Frame(win, padx=10, pady=4)
        bottom_frame.pack(side=tk.BOTTOM, fill=tk.X)

        btn_frame = tk.Frame(bottom_frame)
        btn_frame.pack(fill=tk.X, pady=(4, 6))

        def on_ok():
            names_sel = [n for n, v in selected_vars.items() if v.get()]
            if len(names_sel) > max_count:
                messagebox.showwarning("超過上限", f"最多只能選擇 {max_count} 人！", parent=win)
                return
            target_var.set(", ".join(names_sel))

            # 點選確定時自動帶入所屬課別資訊
            if names_sel:
                first_name = names_sel[0]
                sec_found = person_sec_map.get(first_name) or self.find_section_for_person(first_name)
                if not sec_found:
                    try:
                        cur_tab_txt = notebook.tab(notebook.select(), "text")
                        if cur_tab_txt in sections:
                            sec_found = cur_tab_txt
                    except Exception:
                        pass
                if sec_found:
                    self.f4_section.set(sec_found)

            self.refresh_preview()
            win.destroy()

        def on_clear():
            for var in selected_vars.values():
                var.set(False)

        tk.Button(btn_frame, text="✅ 確定", bg="#27ae60", fg="white", font=("微軟正黑體", 10, "bold"),
                  relief="flat", padx=14, pady=4, command=on_ok).pack(side=tk.LEFT, padx=5)
        if max_count > 1:
            tk.Button(btn_frame, text="❌ 全部清除", bg="#e74c3c", fg="white", font=("微軟正黑體", 10),
                      relief="flat", padx=10, pady=4, command=on_clear).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="取消", font=("微軟正黑體", 10), relief="groove",
                  padx=10, pady=4, command=win.destroy).pack(side=tk.RIGHT, padx=5)

        display_frame = tk.Frame(bottom_frame)
        display_frame.pack(fill=tk.X, pady=(0, 2))
        tk.Label(display_frame, text="已選人員：", font=("微軟正黑體", 9), fg="#555").pack(side=tk.LEFT)
        selected_display = tk.StringVar()
        display_lbl = tk.Label(display_frame, textvariable=selected_display, font=("微軟正黑體", 10, "bold"), fg="#2c3e50")
        display_lbl.pack(side=tk.LEFT)

        def update_display(*args):
            names_sel = [n for n, v in selected_vars.items() if v.get()]
            if names_sel:
                disp_items = []
                for n in names_sel:
                    s = person_sec_map.get(n) or self.find_section_for_person(n)
                    disp_items.append(f"{n} ({s})" if s else n)
                selected_display.set(", ".join(disp_items))
            else:
                selected_display.set("（未選）")

        for var in selected_vars.values():
            var.trace_add("write", update_display)
        update_display()

    def show_location_picker(self):
        """彈出地點選擇視窗（N×A 自適應網格排版，自動填滿視窗，支援多選）"""
        win = tk.Toplevel(self)
        win.title("選擇目的地點（N×A 自適應排版，自動填滿視窗，可多選）")
        win.grab_set()
        win.resizable(True, True)
        win.geometry("920x620")
        win.minsize(600, 420)

        current_raw = self.f4_location.get().strip()
        current_set = set([x.strip() for x in re.split(r'[,，、\s]+', current_raw) if x.strip()])

        loc_vars = {}
        for loc in self._locations:
            loc_vars[loc] = tk.BooleanVar(value=(loc in current_set))

        # 手動自訂地點（取出不在現有清單中的項目）
        manual_locs = [x for x in re.split(r'[,，、\s]+', current_raw) if x.strip() and x.strip() not in self._locations]
        manual_var = tk.StringVar(value="、".join(manual_locs))
        manual_check_var = tk.BooleanVar(value=bool(manual_locs))

        top_f = tk.Frame(win, padx=12, pady=8)
        top_f.pack(fill=tk.X)
        tk.Label(top_f, text="📍 請勾選目的地點（N×A 自適應排版，自動填滿視窗，可多選）：", font=("微軟正黑體", 11, "bold"), fg="#2c3e50").pack(side=tk.LEFT)
        tk.Button(top_f, text="⚙️ 管理常用地點清單", font=("微軟正黑體", 9), bg="#34495e", fg="white", relief="flat",
                  padx=8, pady=2, command=lambda: [self.show_location_manager(), win.lift()]).pack(side=tk.RIGHT)

        # 底部區域：資訊與按鈕
        bottom_frame = tk.Frame(win, padx=14, pady=8)
        bottom_frame.pack(side=tk.BOTTOM, fill=tk.X)

        btn_frame = tk.Frame(bottom_frame)
        btn_frame.pack(fill=tk.X, pady=(4, 6))

        info_frame = tk.Frame(bottom_frame)
        info_frame.pack(fill=tk.X, pady=(0, 2))
        tk.Label(info_frame, text="已選地點：", font=("微軟正黑體", 9), fg="#555").pack(side=tk.LEFT)
        disp_loc_var = tk.StringVar()
        tk.Label(info_frame, textvariable=disp_loc_var, font=("微軟正黑體", 10, "bold"), fg="#2c3e50").pack(side=tk.LEFT)

        route_frame = tk.Frame(bottom_frame)
        route_frame.pack(fill=tk.X, pady=(0, 2))
        tk.Label(route_frame, text="預計行經：", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)
        disp_route_var = tk.StringVar()
        tk.Label(route_frame, textvariable=disp_route_var, font=("微軟正黑體", 9), fg="#d35400").pack(side=tk.LEFT)

        def get_selected_list():
            sel = []
            for loc in self._locations:
                if loc_vars[loc].get():
                    sel.append(loc)
            if manual_check_var.get() and manual_var.get().strip():
                m_parts = [p.strip() for p in re.split(r'[,，、\s]+', manual_var.get().strip()) if p.strip()]
                for mp in m_parts:
                    if mp not in sel:
                        sel.append(mp)
            return sel

        def update_display(*args):
            sel = get_selected_list()
            if sel:
                disp_loc_var.set("、".join(sel))
                disp_route_var.set(f"草屯>{'>'.join(sel)}（返回：{'>'.join(reversed(sel))}>草屯）")
            else:
                disp_loc_var.set("（未選）")
                disp_route_var.set("草屯>（請勾選地點）")

        for var in loc_vars.values():
            var.trace_add("write", update_display)
        manual_check_var.trace_add("write", update_display)

        def on_ok():
            sel = get_selected_list()
            if not sel:
                messagebox.showwarning("請選擇", "請至少勾選或輸入一個地點！", parent=win)
                return
            loc_str = "、".join(sel)
            self.f4_location.set(loc_str)
            depart_str = f"草屯>{'>'.join(sel)}"
            return_str = f"{'>'.join(reversed(sel))}>草屯"
            self.f4_depart_route.set(depart_str)
            self.f4_return_route.set(return_str)
            self.refresh_preview()
            win.destroy()

        def on_clear():
            for var in loc_vars.values():
                var.set(False)
            manual_check_var.set(False)
            manual_var.set("")
            update_display()

        tk.Button(btn_frame, text="✅ 確定", bg="#27ae60", fg="white", font=("微軟正黑體", 10, "bold"),
                  relief="flat", padx=16, pady=4, command=on_ok).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="❌ 全部清除", bg="#e74c3c", fg="white", font=("微軟正黑體", 10),
                  relief="flat", padx=10, pady=4, command=on_clear).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="取消", font=("微軟正黑體", 10), relief="groove",
                  padx=10, pady=4, command=win.destroy).pack(side=tk.RIGHT, padx=5)

        # 中間 N×A 卡片式網格清單（依視窗大小動態排版、完全填滿可視區域）
        container = tk.Frame(win, padx=10, pady=4)
        container.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(container, highlightthickness=0)
        sb = ttk.Scrollbar(container, orient=tk.VERTICAL, command=canvas.yview)
        inner = tk.Frame(canvas)

        cw = canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)
        def _on_destroy(event):
            if event.widget == win:
                canvas.unbind_all("<MouseWheel>")
        win.bind("<Destroy>", _on_destroy)

        # 建立所有地點卡片與勾選方塊
        cards = []
        for loc in self._locations:
            f_card = tk.Frame(inner, bg="#ffffff", relief="groove", bd=1, cursor="hand2")
            cb = ttk.Checkbutton(f_card, text=f" {loc}", variable=loc_vars[loc])
            cb.pack(fill=tk.BOTH, expand=True, padx=4, pady=6)
            f_card.bind("<Button-1>", lambda e, v=loc_vars[loc]: v.set(not v.get()))
            cards.append(f_card)

        # 手動自訂地點卡片
        f_man = tk.Frame(inner, bg="#ffffff", relief="groove", bd=1)
        m_box = tk.Frame(f_man, bg="#ffffff")
        m_box.pack(fill=tk.X, padx=10, pady=6)
        cb_m = ttk.Checkbutton(m_box, text="  手動自訂其他地點：", variable=manual_check_var)
        cb_m.pack(side=tk.LEFT)
        e_manual = ttk.Entry(m_box, textvariable=manual_var)
        e_manual.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 0))

        def _on_manual_edit(ev=None):
            if manual_var.get().strip():
                manual_check_var.set(True)
            update_display()
        e_manual.bind("<KeyRelease>", _on_manual_edit)

        # N×A 動態自適應網格重排（拿掉 5x5 限制，自動填滿視窗）
        cur_cols = [0]
        def relayout(w):
            if w <= 100:
                w = 920
            # 依畫布寬度計算最適欄數 A（每欄約 165~190px，最少2欄，最多10欄）
            cols = max(2, min(10, w // 175))
            if cols == cur_cols[0]:
                return
            cur_cols[0] = cols

            # 重設欄位權重，使每欄平分並橫向拉伸填滿
            for c in range(12):
                inner.columnconfigure(c, weight=0)
            for c in range(cols):
                inner.columnconfigure(c, weight=1)

            # 將卡片排入 N 列 × A 欄中，每一格均自動填滿
            for idx, card in enumerate(cards):
                r = idx // cols
                c = idx % cols
                card.grid(row=r, column=c, padx=3, pady=3, sticky="nsew")
                inner.rowconfigure(r, weight=1)

            num_rows = (len(cards) + cols - 1) // cols
            f_man.grid(row=num_rows, column=0, columnspan=cols, padx=3, pady=6, sticky="ew")
            inner.rowconfigure(num_rows, weight=0)
            inner.update_idletasks()
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _on_canvas_configure(e):
            canvas.itemconfig(cw, width=e.width)
            relayout(e.width)

        canvas.bind("<Configure>", _on_canvas_configure)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        # 初始排版
        relayout(920)
        update_display()

    # =========================================================================
    # 法院清單 輔助函式與管理視窗
    # =========================================================================
    def _load_courts(self):
        """從 JSON 讀取法院清單"""
        default = ["臺灣南投地方法院", "臺灣南投地方法院埔里簡易庭", "臺灣臺中地方法院", "臺灣彰化地方法院", "草屯鎮公所調解委員會"]
        if os.path.exists(self._court_file):
            try:
                with open(self._court_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, list) and data:
                    return data
            except Exception:
                pass
        return default

    def _save_courts(self):
        """儲存法院清單到 JSON"""
        try:
            with open(self._court_file, "w", encoding="utf-8") as f:
                json.dump(self._courts, f, ensure_ascii=False, indent=2)
        except Exception as e:
            messagebox.showerror("儲存失敗", f"無法儲存法院清單：{str(e)}")

    def _save_current_court_name(self):
        """將當前輸入的法院名稱存入法院清單"""
        name = self.f6_court_name.get().strip()
        if not name:
            messagebox.showwarning("提示", "請先輸入囑託機關名稱！")
            return
        if name not in self._courts:
            self._courts.append(name)
            self._save_courts()
            if hasattr(self, 'f6_court_combo'):
                self.f6_court_combo['values'] = self._courts
            messagebox.showinfo("已新增", f"已將「{name}」存入囑託機關清單，後續可直接下拉選取！")
        else:
            messagebox.showinfo("已存在", f"「{name}」已在清單中，可直接下拉選取。")

    def show_court_manager(self):
        """管理法院清單視窗（支援新增與刪除）"""
        win = tk.Toplevel(self)
        win.title("管理囑託機關清單")
        win.geometry("460x380")
        win.grab_set()
        win.resizable(True, True)

        top = tk.Frame(win, padx=12, pady=8, bg="#edf2f7", relief="groove", bd=1)
        top.pack(fill=tk.X, padx=12, pady=8)
        tk.Label(top, text="新增機關：", bg="#edf2f7", font=("微軟正黑體", 9)).pack(side=tk.LEFT)
        new_crt_var = tk.StringVar()
        ttk.Entry(top, textvariable=new_crt_var, width=22).pack(side=tk.LEFT, padx=4)

        def add_crt():
            cname = new_crt_var.get().strip()
            if not cname:
                return
            if cname not in self._courts:
                self._courts.append(cname)
                self._save_courts()
                refresh_list()
                if hasattr(self, 'f6_court_combo'):
                    self.f6_court_combo['values'] = self._courts
            new_crt_var.set("")

        tk.Button(top, text="➕ 新增", bg="#2980b9", fg="white", font=("微軟正黑體", 9, "bold"), relief="flat",
                  padx=8, pady=2, command=add_crt).pack(side=tk.LEFT, padx=3)

        btn_row = tk.Frame(win, padx=12, pady=8)
        btn_row.pack(side=tk.BOTTOM, fill=tk.X)

        def del_crt():
            sel = lb.curselection()
            if not sel:
                messagebox.showwarning("請選取", "請先點選要刪除的機關！", parent=win)
                return
            cname = self._courts[sel[0]]
            if messagebox.askyesno("確認刪除", f"確定要刪除「{cname}」？", parent=win):
                self._courts.pop(sel[0])
                self._save_courts()
                refresh_list()
                if hasattr(self, 'f6_court_combo'):
                    self.f6_court_combo['values'] = self._courts

        tk.Button(btn_row, text="🗑️ 刪除選取", bg="#e74c3c", fg="white", relief="flat",
                  padx=8, pady=4, command=del_crt).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_row, text="關閉", relief="groove", padx=8, pady=4, command=win.destroy).pack(side=tk.RIGHT, padx=5)

        listbox_frame = tk.Frame(win, padx=12)
        listbox_frame.pack(fill=tk.BOTH, expand=True)
        tk.Label(listbox_frame, text="已存囑託機關清單（點選後可刪除）：", font=("微軟正黑體", 9)).pack(anchor="w")
        lb = tk.Listbox(listbox_frame, selectmode=tk.SINGLE, font=("微軟正黑體", 11), height=8)
        lb_sb = ttk.Scrollbar(listbox_frame, orient=tk.VERTICAL, command=lb.yview)
        lb.configure(yscrollcommand=lb_sb.set)
        lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        lb_sb.pack(side=tk.RIGHT, fill=tk.Y)

        def refresh_list():
            lb.delete(0, tk.END)
            for c in self._courts:
                lb.insert(tk.END, c)
        refresh_list()

    def import_roster_dialog(self, parent_win, cur_sec, refresh_cb):
        """彈出批次/檔案匯入人員名單對話框"""
        iwin = tk.Toplevel(parent_win)
        iwin.title(f"批次/檔案匯入人員 - {cur_sec}")
        iwin.geometry("480x290")
        iwin.grab_set()
        iwin.resizable(True, True)

        top_f = tk.Frame(iwin, padx=12, pady=8)
        top_f.pack(fill=tk.X)
        tk.Label(top_f, text=f"目標課別：{cur_sec}", font=("微軟正黑體", 11, "bold"), fg="#2c3e50").pack(side=tk.LEFT)

        def choose_file():
            fpath = filedialog.askopenfilename(
                parent=iwin,
                title="選擇名單檔案",
                filetypes=[("文字檔與CSV (*.txt;*.csv;*.tsv)", "*.txt;*.csv;*.tsv"), ("所有檔案 (*.*)", "*.*")]
            )
            if not fpath:
                return
            content = ""
            for enc in ["utf-8-sig", "utf-8", "cp950", "big5", "gbk"]:
                try:
                    with open(fpath, "r", encoding=enc) as fp:
                        content = fp.read()
                    break
                except Exception:
                    continue
            if not content:
                messagebox.showerror("錯誤", "無法讀取檔案內容或編碼不支援！", parent=iwin)
                return
            txt_box.delete("1.0", tk.END)
            txt_box.insert("1.0", content)

        def do_import():
            raw_text = txt_box.get("1.0", tk.END).strip()
            if not raw_text:
                messagebox.showwarning("提示", "內容為空，請先輸入或讀取名單！", parent=iwin)
                return
            items = [x.strip() for x in re.split(r'[\r\n,，、\s\t/|]+', raw_text) if x.strip()]
            if not items:
                messagebox.showwarning("提示", "未解析到有效姓名！", parent=iwin)
                return
            added = 0
            skipped = 0
            for name in items:
                if name not in self._roster[cur_sec]:
                    self._roster[cur_sec].append(name)
                    added += 1
                else:
                    skipped += 1
            self._save_roster()
            refresh_cb()
            messagebox.showinfo("匯入完成", f"成功匯入 {added} 位人員至【{cur_sec}】！\n（重複略過 {skipped} 位）", parent=iwin)
            iwin.destroy()

        # 頂部操作按鈕（立即看見）
        tk.Button(top_f, text="✔️ 立即匯入", bg="#27ae60", fg="white", relief="flat",
                  font=("微軟正黑體", 9, "bold"), padx=10, pady=3, command=do_import).pack(side=tk.RIGHT, padx=3)
        tk.Button(top_f, text="📁 讀取檔案 (.txt / .csv)", bg="#3498db", fg="white", relief="flat",
                  font=("微軟正黑體", 9), padx=8, pady=3, command=choose_file).pack(side=tk.RIGHT, padx=3)

        # 底部按鈕
        btn_f = tk.Frame(iwin, padx=12, pady=8)
        btn_f.pack(side=tk.BOTTOM, fill=tk.X)
        tk.Button(btn_f, text="✔️ 確認匯入新增", bg="#27ae60", fg="white", relief="flat",
                  font=("微軟正黑體", 10, "bold"), padx=14, pady=4, command=do_import).pack(side=tk.LEFT)
        tk.Button(btn_f, text="取消", relief="groove", font=("微軟正黑體", 10), padx=10, pady=4,
                  command=iwin.destroy).pack(side=tk.RIGHT)

        lbl = tk.Label(iwin, text="請在下方貼上姓名（支援換行、逗號、頓號或空格分隔）：", font=("微軟正黑體", 9), fg="#555")
        lbl.pack(anchor="w", padx=12, pady=(2, 2))

        # 中間文字輸入區（限制為 5 列高，不拉太深）
        txt_frame = tk.Frame(iwin, padx=12)
        txt_frame.pack(fill=tk.BOTH, expand=True)
        txt_box = tk.Text(txt_frame, font=("微軟正黑體", 10), wrap="word", height=5)
        sb = ttk.Scrollbar(txt_frame, orient="vertical", command=txt_box.yview)
        txt_box.configure(yscrollcommand=sb.set)
        txt_box.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

    def import_location_dialog(self, parent_win, refresh_cb):
        """彈出批次/檔案匯入地點清單對話框"""
        iwin = tk.Toplevel(parent_win)
        iwin.title("批次/檔案匯入地點清單")
        iwin.geometry("480x290")
        iwin.grab_set()
        iwin.resizable(True, True)

        top_f = tk.Frame(iwin, padx=12, pady=8)
        top_f.pack(fill=tk.X)
        tk.Label(top_f, text="匯入地點清單", font=("微軟正黑體", 11, "bold"), fg="#2c3e50").pack(side=tk.LEFT)

        def choose_file():
            fpath = filedialog.askopenfilename(
                parent=iwin,
                title="選擇地點檔案",
                filetypes=[("文字檔與CSV (*.txt;*.csv;*.tsv)", "*.txt;*.csv;*.tsv"), ("所有檔案 (*.*)", "*.*")]
            )
            if not fpath:
                return
            content = ""
            for enc in ["utf-8-sig", "utf-8", "cp950", "big5", "gbk"]:
                try:
                    with open(fpath, "r", encoding=enc) as fp:
                        content = fp.read()
                    break
                except Exception:
                    continue
            if not content:
                messagebox.showerror("錯誤", "無法讀取檔案內容或編碼不支援！", parent=iwin)
                return
            txt_box.delete("1.0", tk.END)
            txt_box.insert("1.0", content)

        def do_import():
            raw_text = txt_box.get("1.0", tk.END).strip()
            if not raw_text:
                messagebox.showwarning("提示", "內容為空，請先輸入或讀取地點！", parent=iwin)
                return
            items = [x.strip() for x in re.split(r'[\r\n,，、\s\t/|]+', raw_text) if x.strip()]
            if not items:
                messagebox.showwarning("提示", "未解析到有效地點！", parent=iwin)
                return
            added = 0
            skipped = 0
            for loc in items:
                if loc not in self._locations:
                    self._locations.append(loc)
                    added += 1
                else:
                    skipped += 1
            self._save_locations()
            refresh_cb()
            self._rebuild_f4_onpage_locations()
            messagebox.showinfo("匯入完成", f"成功匯入 {added} 個地點！\n（重複略過 {skipped} 個）", parent=iwin)
            iwin.destroy()

        # 頂部操作按鈕
        tk.Button(top_f, text="✔️ 立即匯入", bg="#27ae60", fg="white", relief="flat",
                  font=("微軟正黑體", 9, "bold"), padx=10, pady=3, command=do_import).pack(side=tk.RIGHT, padx=3)
        tk.Button(top_f, text="📁 讀取檔案 (.txt / .csv)", bg="#3498db", fg="white", relief="flat",
                  font=("微軟正黑體", 9), padx=8, pady=3, command=choose_file).pack(side=tk.RIGHT, padx=3)

        # 底部按鈕
        btn_f = tk.Frame(iwin, padx=12, pady=8)
        btn_f.pack(side=tk.BOTTOM, fill=tk.X)
        tk.Button(btn_f, text="✔️ 確認匯入新增", bg="#27ae60", fg="white", relief="flat",
                  font=("微軟正黑體", 10, "bold"), padx=14, pady=4, command=do_import).pack(side=tk.LEFT)
        tk.Button(btn_f, text="取消", relief="groove", font=("微軟正黑體", 10), padx=10, pady=4,
                  command=iwin.destroy).pack(side=tk.RIGHT)

        lbl = tk.Label(iwin, text="請在下方貼上地點（支援換行、逗號、頓號或空格分隔）：", font=("微軟正黑體", 9), fg="#555")
        lbl.pack(anchor="w", padx=12, pady=(2, 2))

        txt_frame = tk.Frame(iwin, padx=12)
        txt_frame.pack(fill=tk.BOTH, expand=True)
        txt_box = tk.Text(txt_frame, font=("微軟正黑體", 10), wrap="word", height=5)
        sb = ttk.Scrollbar(txt_frame, orient="vertical", command=txt_box.yview)
        txt_box.configure(yscrollcommand=sb.set)
        txt_box.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

    def show_roster_manager(self):
        """人員名單管理視窗"""
        win = tk.Toplevel(self)
        win.title("管理人員名單")
        win.geometry("460x400")
        win.grab_set()
        win.resizable(True, True)

        cur_section = tk.StringVar(value=self.f4_section.get())

        top = tk.Frame(win, padx=12, pady=6)
        top.pack(fill=tk.X)
        tk.Label(top, text="課別：", font=("微軟正黑體", 10, "bold")).pack(side=tk.LEFT)
        section_combo = ttk.Combobox(top, textvariable=cur_section, values=["第一課", "第二課", "第三課"],
                                     state="readonly", width=10)
        section_combo.pack(side=tk.LEFT, padx=5)

        # 新增與匯入置頂放置，馬上能看見
        add_frame = tk.Frame(win, padx=10, pady=6, bg="#edf2f7", relief="groove", bd=1)
        add_frame.pack(fill=tk.X, padx=12, pady=(0, 6))
        tk.Label(add_frame, text="新增姓名：", bg="#edf2f7", font=("微軟正黑體", 9)).pack(side=tk.LEFT)
        new_name_var = tk.StringVar()
        e_new = ttk.Entry(add_frame, textvariable=new_name_var, width=12)
        e_new.pack(side=tk.LEFT, padx=4)

        def add_person():
            name = new_name_var.get().strip()
            if not name:
                messagebox.showwarning("請輸入", "請輸入姓名！", parent=win)
                return
            sec = cur_section.get()
            if name not in self._roster[sec]:
                self._roster[sec].append(name)
                refresh_list()
            new_name_var.set("")

        tk.Button(add_frame, text="➕ 新增", bg="#2980b9", fg="white", font=("微軟正黑體", 9, "bold"), relief="flat",
                  padx=8, pady=2, command=add_person).pack(side=tk.LEFT, padx=3)
        tk.Button(add_frame, text="📁 批次/檔案匯入...", bg="#8e44ad", fg="white", font=("微軟正黑體", 9, "bold"), relief="flat",
                  padx=8, pady=2, command=lambda: self.import_roster_dialog(win, cur_section.get(), refresh_list)).pack(side=tk.LEFT, padx=5)

        # 底部按鈕
        btn_row = tk.Frame(win, padx=12, pady=8)
        btn_row.pack(side=tk.BOTTOM, fill=tk.X)

        def del_person():
            sel = lb.curselection()
            if not sel:
                messagebox.showwarning("請選取", "請先點選要刪除的人員！", parent=win)
                return
            sec = cur_section.get()
            idx = sel[0]
            name = self._roster[sec][idx]
            if messagebox.askyesno("確認刪除", f"確定要刪除「{name}」？", parent=win):
                self._roster[sec].pop(idx)
                refresh_list()

        tk.Button(btn_row, text="🗑️ 刪除選取", bg="#e74c3c", fg="white", relief="flat",
                  padx=8, pady=4, command=del_person).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_row, text="💾 儲存名單", bg="#27ae60", fg="white", relief="flat", padx=8, pady=4,
                  command=lambda: [self._save_roster(), messagebox.showinfo("已儲存", "人員名單已儲存！", parent=win)]).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_row, text="關閉", relief="groove", padx=8, pady=4, command=win.destroy).pack(side=tk.RIGHT, padx=5)

        # 中間人員清單列表
        listbox_frame = tk.Frame(win, padx=12)
        listbox_frame.pack(fill=tk.BOTH, expand=True)
        tk.Label(listbox_frame, text="人員清單（點選後可刪除）：", font=("微軟正黑體", 9)).pack(anchor="w")
        lb = tk.Listbox(listbox_frame, selectmode=tk.SINGLE, font=("微軟正黑體", 11), height=8)
        lb_sb = ttk.Scrollbar(listbox_frame, orient=tk.VERTICAL, command=lb.yview)
        lb.configure(yscrollcommand=lb_sb.set)
        lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        lb_sb.pack(side=tk.RIGHT, fill=tk.Y)

        def refresh_list():
            lb.delete(0, tk.END)
            for name in self._roster.get(cur_section.get(), []):
                lb.insert(tk.END, name)

        refresh_list()
        section_combo.bind("<<ComboboxSelected>>", lambda ev: refresh_list())

    def show_location_manager(self):
        """地點清單管理視窗"""
        win = tk.Toplevel(self)
        win.title("管理地點清單")
        win.geometry("450x380")
        win.grab_set()
        win.resizable(True, True)

        # 新增與匯入置頂放置，馬上能看見
        add_frame = tk.Frame(win, padx=10, pady=6, bg="#edf2f7", relief="groove", bd=1)
        add_frame.pack(fill=tk.X, padx=12, pady=8)
        tk.Label(add_frame, text="新增地點：", bg="#edf2f7", font=("微軟正黑體", 9)).pack(side=tk.LEFT)
        new_loc_var = tk.StringVar()
        ttk.Entry(add_frame, textvariable=new_loc_var, width=14).pack(side=tk.LEFT, padx=4)

        def add_loc():
            loc = new_loc_var.get().strip()
            if not loc:
                return
            if loc not in self._locations:
                self._locations.append(loc)
                refresh_list()
                self._rebuild_f4_onpage_locations()
            new_loc_var.set("")

        tk.Button(add_frame, text="➕ 新增", bg="#2980b9", fg="white", font=("微軟正黑體", 9, "bold"), relief="flat",
                  padx=8, pady=2, command=add_loc).pack(side=tk.LEFT, padx=3)
        tk.Button(add_frame, text="📁 批次/檔案匯入...", bg="#8e44ad", fg="white", font=("微軟正黑體", 9, "bold"), relief="flat",
                  padx=8, pady=2, command=lambda: self.import_location_dialog(win, refresh_list)).pack(side=tk.LEFT, padx=5)

        # 底部按鈕
        btn_row = tk.Frame(win, padx=12, pady=8)
        btn_row.pack(side=tk.BOTTOM, fill=tk.X)

        def del_loc():
            sel = lb.curselection()
            if not sel:
                messagebox.showwarning("請選取", "請先點選要刪除的地點！", parent=win)
                return
            loc = self._locations[sel[0]]
            if messagebox.askyesno("確認刪除", f"確定要刪除「{loc}」？", parent=win):
                self._locations.pop(sel[0])
                refresh_list()
                self._rebuild_f4_onpage_locations()

        tk.Button(btn_row, text="🗑️ 刪除選取", bg="#e74c3c", fg="white", relief="flat",
                  padx=8, pady=4, command=del_loc).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_row, text="💾 儲存地點", bg="#27ae60", fg="white", relief="flat", padx=8, pady=4,
                  command=lambda: [self._save_locations(), messagebox.showinfo("已儲存", "地點清單已儲存！", parent=win)]).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_row, text="關閉", relief="groove", padx=8, pady=4, command=win.destroy).pack(side=tk.RIGHT, padx=5)

        # 中間地點清單列表
        listbox_frame = tk.Frame(win, padx=12)
        listbox_frame.pack(fill=tk.BOTH, expand=True)
        tk.Label(listbox_frame, text="地點清單（點選後可刪除）：", font=("微軟正黑體", 9)).pack(anchor="w")
        lb = tk.Listbox(listbox_frame, selectmode=tk.SINGLE, font=("微軟正黑體", 11), height=8)
        lb_sb = ttk.Scrollbar(listbox_frame, orient=tk.VERTICAL, command=lb.yview)
        lb.configure(yscrollcommand=lb_sb.set)
        lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        lb_sb.pack(side=tk.RIGHT, fill=tk.Y)

        def refresh_list():
            lb.delete(0, tk.END)
            for loc in self._locations:
                lb.insert(tk.END, loc)
        refresh_list()

    # =========================================================================
    # 建立表單四：派車單
    # =========================================================================
    def create_form_template_4(self):
        f = tk.Frame(self.scrollable_form, bg=self.P["surface"], padx=10, pady=10)
        self.form_frames[0] = f

        # 1. 機關標題與申請人資訊
        sec1 = ttk.LabelFrame(f, text="【機關標題與申請人資訊】")
        sec1.pack(fill=tk.X, pady=5)

        r_title = tk.Frame(sec1, padx=8, pady=4)
        r_title.pack(fill=tk.X)
        tk.Label(r_title, text="機關名稱：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_title = ttk.Entry(r_title, textvariable=self.f4_title, width=26)
        e_title.pack(side=tk.LEFT, padx=5)
        e_title.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_title, text="（預設「南投縣草屯地政事務所」）", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        r_app = tk.Frame(sec1, padx=8, pady=4)
        r_app.pack(fill=tk.X)
        tk.Label(r_app, text="申請課別：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        sec_combo = ttk.Combobox(r_app, textvariable=self.f4_section,
                                  values=["第一課", "第二課", "第三課"], state="readonly", width=10)
        sec_combo.pack(side=tk.LEFT, padx=5)
        sec_combo.bind("<<ComboboxSelected>>", lambda ev: self.refresh_preview())

        tk.Label(r_app, text="職稱：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(10, 0))
        e_job = ttk.Entry(r_app, textvariable=self.f4_job_title, width=8)
        e_job.pack(side=tk.LEFT, padx=5)
        e_job.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        tk.Label(r_app, text="申請人姓名：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(10, 0))
        e_app = ttk.Entry(r_app, textvariable=self.f4_applicant, width=10)
        e_app.pack(side=tk.LEFT, padx=5)
        e_app.bind("<KeyRelease>", lambda ev: [self.auto_update_section_from_person(self.f4_applicant.get()), self.refresh_preview()])
        tk.Button(r_app, text="👤 選人員", font=("微軟正黑體", 8), bg="#3498db", fg="white", relief="flat",
                  command=lambda: self.show_personnel_picker(self.f4_applicant, 1, "選擇申請人姓名")).pack(side=tk.LEFT)

        r_drv = tk.Frame(sec1, padx=8, pady=4)
        r_drv.pack(fill=tk.X)
        tk.Label(r_drv, text="司機姓名：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_drv = ttk.Entry(r_drv, textvariable=self.f4_driver, width=10)
        e_drv.pack(side=tk.LEFT, padx=5)
        e_drv.bind("<KeyRelease>", lambda ev: [self.auto_update_section_from_person(self.f4_driver.get()) if not self.f4_applicant.get().strip() else None, self.refresh_preview()])
        tk.Button(r_drv, text="同申請人", font=("微軟正黑體", 8), bg="#27ae60", fg="white", relief="flat",
                  command=lambda: [self.f4_driver.set(self.f4_applicant.get()), self.auto_update_section_from_person(self.f4_applicant.get()), self.refresh_preview()]).pack(side=tk.LEFT, padx=2)
        tk.Button(r_drv, text="👤 選人員", font=("微軟正黑體", 8), bg="#3498db", fg="white", relief="flat",
                  command=lambda: self.show_personnel_picker(self.f4_driver, 1, "選擇司機姓名")).pack(side=tk.LEFT, padx=2)

        tk.Label(r_drv, text="駕照號碼：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(15, 0))
        e_lic = ttk.Entry(r_drv, textvariable=self.f4_license_no, width=16)
        e_lic.pack(side=tk.LEFT, padx=5)
        e_lic.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_drv, text="（可留白）", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        # 2. 共同用車人員
        sec2 = ttk.LabelFrame(f, text="【共同用車人員（預設空白，最多8人）】")
        sec2.pack(fill=tk.X, pady=5)

        r_pass = tk.Frame(sec2, padx=8, pady=6)
        r_pass.pack(fill=tk.X)
        tk.Label(r_pass, text="已選人員：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        pass_display = tk.Label(r_pass, textvariable=self.f4_passengers,
                                 font=("微軟正黑體", 10, "bold"), fg="#2980b9", width=28, anchor="w")
        pass_display.pack(side=tk.LEFT, padx=5)
        tk.Button(r_pass, text="👥 選擇共同人員...", font=("微軟正黑體", 10), bg="#3498db", fg="white",
                  relief="flat", padx=8, pady=2,
                  command=lambda: self.show_personnel_picker(self.f4_passengers, 8, "選擇共同用車人員（最多8人）")).pack(side=tk.LEFT, padx=5)
        tk.Button(r_pass, text="清除", font=("微軟正黑體", 9), bg="#f1f2f6", fg="#57606f", relief="groove",
                  padx=5, command=lambda: [self.f4_passengers.set(""), self.refresh_preview()]).pack(side=tk.LEFT)
        tk.Label(r_pass, text="💡 原始表格含8格姓名欄位，預設空白。", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT, padx=8)

        # 3. 行程資訊
        sec3 = ttk.LabelFrame(f, text="【用車日期、時間與地點】")
        sec3.pack(fill=tk.X, pady=5)

        r_date = tk.Frame(sec3, padx=8, pady=4)
        r_date.pack(fill=tk.X)
        tk.Label(r_date, text="派車日期：民國", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_y = ttk.Entry(r_date, textvariable=self.f4_year, width=4)
        e_y.pack(side=tk.LEFT, padx=2)
        e_y.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_date, text="年").pack(side=tk.LEFT)
        e_mo = ttk.Entry(r_date, textvariable=self.f4_month, width=3)
        e_mo.pack(side=tk.LEFT, padx=2)
        e_mo.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_date, text="月").pack(side=tk.LEFT)
        e_da = ttk.Entry(r_date, textvariable=self.f4_day, width=3)
        e_da.pack(side=tk.LEFT, padx=2)
        e_da.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_date, text="日").pack(side=tk.LEFT)

        r_tm = tk.Frame(sec3, padx=8, pady=4)
        r_tm.pack(fill=tk.X)
        tk.Label(r_tm, text="出發時間：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_dt = ttk.Entry(r_tm, textvariable=self.f4_depart_time, width=14)
        e_dt.pack(side=tk.LEFT, padx=5)
        e_dt.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_tm, text="返回時間：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(10, 0))
        e_rt = ttk.Entry(r_tm, textvariable=self.f4_return_time, width=14)
        e_rt.pack(side=tk.LEFT, padx=5)
        e_rt.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_tm, text="（預設：08:00、17:00，可自由修改）", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        r_loc = tk.Frame(sec3, padx=8, pady=4)
        r_loc.pack(fill=tk.X)
        tk.Label(r_loc, text="地　　點：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_loc = ttk.Entry(r_loc, textvariable=self.f4_location, width=32)
        e_loc.pack(side=tk.LEFT, padx=5)

        def on_loc_key(ev=None):
            loc = self.f4_location.get().strip()
            cur_dr = self.f4_depart_route.get().strip()
            if loc and (not cur_dr or cur_dr.startswith("草屯>")):
                parts = [p.strip() for p in re.split(r'[,，、\s]+', loc) if p.strip()]
                if parts:
                    self.f4_depart_route.set(f"草屯>{'>'.join(parts)}")
                    self.f4_return_route.set(f"{'>'.join(reversed(parts))}>草屯")
            self.refresh_preview()

        e_loc.bind("<KeyRelease>", on_loc_key)
        tk.Button(r_loc, text="📍 選擇地點（開啟選單視窗）...", font=("微軟正黑體", 9, "bold"), bg="#9b59b6", fg="white",
                  relief="flat", padx=10, pady=2,
                  command=self.show_location_picker).pack(side=tk.LEFT, padx=5)

        r_purp = tk.Frame(sec3, padx=8, pady=4)
        r_purp.pack(fill=tk.X)
        tk.Label(r_purp, text="事　　由：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        self.f4_purpose_combo = ttk.Combobox(r_purp, textvariable=self.f4_purpose, values=self.f4_recent_purposes, width=44)
        self.f4_purpose_combo.pack(side=tk.LEFT, padx=5)
        self.f4_purpose_combo.bind("<<ComboboxSelected>>", lambda ev: [self.record_recent_purpose(self.f4_purpose.get()), self.refresh_preview()])
        self.f4_purpose_combo.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        self.f4_purpose_combo.bind("<FocusOut>", lambda ev: self.record_recent_purpose(self.f4_purpose.get()))
        self.f4_purpose_combo.bind("<Return>", lambda ev: self.record_recent_purpose(self.f4_purpose.get()))

        tk.Button(r_purp, text="📌 記住此事由", font=("微軟正黑體", 8, "bold"), bg="#3498db", fg="white", relief="flat",
                  padx=6, pady=2, command=lambda: self.record_recent_purpose(self.f4_purpose.get())).pack(side=tk.LEFT, padx=3)

        # 近三次事由快速選填列
        r_rec_purp = tk.Frame(sec3, padx=8, pady=2)
        r_rec_purp.pack(fill=tk.X)
        tk.Label(r_rec_purp, text="🕒 近三次常用事由（點選直接帶入）：", font=("微軟正黑體", 9, "bold"), fg="#2980b9").pack(side=tk.LEFT)
        self.f4_recent_purp_pills_frame = tk.Frame(r_rec_purp)
        self.f4_recent_purp_pills_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self._update_recent_purposes_ui()

        # 4. 行車記錄與加油單
        sec4 = ttk.LabelFrame(f, text="【行車記錄與加油單（可選填）】")
        sec4.pack(fill=tk.X, pady=5)

        r_route = tk.Frame(sec4, padx=8, pady=4)
        r_route.pack(fill=tk.X)
        tk.Label(r_route, text="出發行經地點：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_dr = ttk.Entry(r_route, textvariable=self.f4_depart_route, width=16)
        e_dr.pack(side=tk.LEFT, padx=5)
        e_dr.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_route, text="返回行經地點：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(8, 0))
        e_rr = ttk.Entry(r_route, textvariable=self.f4_return_route, width=16)
        e_rr.pack(side=tk.LEFT, padx=5)
        e_rr.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_route, text="（預設：草屯>選填地點，輸入出發自動反轉）", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        r_mile = tk.Frame(sec4, padx=8, pady=4)
        r_mile.pack(fill=tk.X)
        tk.Label(r_mile, text="起點里程：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_sml = ttk.Entry(r_mile, textvariable=self.f4_start_mileage, width=7)
        e_sml.pack(side=tk.LEFT, padx=2)
        e_sml.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_mile, text="迄點里程：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(5, 0))
        e_eml = ttk.Entry(r_mile, textvariable=self.f4_end_mileage, width=7)
        e_eml.pack(side=tk.LEFT, padx=2)
        e_eml.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_mile, text="行駛公里數：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(5, 0))
        e_ml = ttk.Entry(r_mile, textvariable=self.f4_mileage, width=7)
        e_ml.pack(side=tk.LEFT, padx=2)
        e_ml.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        tk.Label(r_mile, text="核發加油單：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(10, 0))
        e_fl = ttk.Entry(r_mile, textvariable=self.f4_fuel_liter, width=6)
        e_fl.pack(side=tk.LEFT, padx=2)
        e_fl.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_mile, text="公升", font=("微軟正黑體", 10)).pack(side=tk.LEFT)

        r_nt = tk.Frame(sec4, padx=8, pady=4)
        r_nt.pack(fill=tk.X)
        tk.Label(r_nt, text="備　　註：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_nt = ttk.Entry(r_nt, textvariable=self.f4_note, width=48)
        e_nt.pack(side=tk.LEFT, padx=5)
        e_nt.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        # 5. 人員名單管理
        sec5 = ttk.LabelFrame(f, text="【人員名單與地點管理】")
        sec5.pack(fill=tk.X, pady=5)

        r_mgmt = tk.Frame(sec5, padx=8, pady=6)
        r_mgmt.pack(fill=tk.X)
        tk.Button(r_mgmt, text="📋 管理人員名單", font=("微軟正黑體", 10), bg="#34495e", fg="white",
                  relief="flat", padx=10, pady=4,
                  command=self.show_roster_manager).pack(side=tk.LEFT, padx=5)
        tk.Button(r_mgmt, text="📍 管理地點清單", font=("微軟正黑體", 10), bg="#34495e", fg="white",
                  relief="flat", padx=10, pady=4,
                  command=self.show_location_manager).pack(side=tk.LEFT, padx=10)
        tk.Label(r_mgmt, text="💡 人員名冊預設為空白，支援批次與檔案匯入；維護後自動永久保留。",
                 font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT, padx=10)

    # =========================================================================
    # 建立表單一：地政規費退還申請書 (14 欄表格)
    # =========================================================================
    def create_form_template_1(self):
        f = tk.Frame(self.scrollable_form, bg=self.P["surface"], padx=10, pady=10)
        self.form_frames[1] = f

        sec1 = ttk.LabelFrame(f, text="【基本資訊】")
        sec1.pack(fill=tk.X, pady=5)
        
        r0 = tk.Frame(sec1, padx=8, pady=4)
        r0.pack(fill=tk.X)
        tk.Label(r0, text="受文機關：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        ttk.Entry(r0, textvariable=self.f1_agency, width=28).pack(side=tk.LEFT, padx=5)
        
        tk.Label(r0, text="申請日期：民國", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(10, 2))
        ttk.Entry(r0, textvariable=self.f1_app_y, width=4).pack(side=tk.LEFT)
        tk.Label(r0, text="年", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        ttk.Entry(r0, textvariable=self.f1_app_m, width=3).pack(side=tk.LEFT)
        tk.Label(r0, text="月", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        ttk.Entry(r0, textvariable=self.f1_app_d, width=3).pack(side=tk.LEFT)
        tk.Label(r0, text="日", font=("微軟正黑體", 10)).pack(side=tk.LEFT)

        sec2 = ttk.LabelFrame(f, text="【申請退費原因（單選，預設空白由本人填寫）】")
        sec2.pack(fill=tk.X, pady=5)
        r_reason = tk.Frame(sec2, padx=8, pady=4)
        r_reason.pack(fill=tk.X)
        ttk.Radiobutton(r_reason, text="案件駁回", variable=self.f1_reason_type, value="reject", 
                        command=self.refresh_preview).pack(side=tk.LEFT, padx=6)
        ttk.Radiobutton(r_reason, text="案件撤回", variable=self.f1_reason_type, value="withdraw", 
                        command=self.refresh_preview).pack(side=tk.LEFT, padx=6)
        ttk.Radiobutton(r_reason, text="其他依法令應予退還：", variable=self.f1_reason_type, value="other", 
                        command=self.refresh_preview).pack(side=tk.LEFT, padx=(6, 2))
        e_oth = ttk.Entry(r_reason, textvariable=self.f1_reason_other_desc, width=16)
        e_oth.pack(side=tk.LEFT, padx=2)
        e_oth.bind("<KeyRelease>", lambda ev: [self.f1_reason_type.set("other"), self.refresh_preview()])
        
        def clear_f1_reason():
            self.f1_reason_type.set("")
            self.f1_reason_other_desc.set("")
            self.refresh_preview()
            
        tk.Button(r_reason, text="↺ 設為空白", font=("微軟正黑體", 8), bg="#f1f2f6", fg="#57606f", 
                  relief="groove", padx=5, pady=1, command=clear_f1_reason).pack(side=tk.LEFT, padx=10)

        sec3 = ttk.LabelFrame(f, text="【原申請案號（預設空白，勾選或切換後方可帶入）】")
        sec3.pack(fill=tk.X, pady=5)
        
        r_mode = tk.Frame(sec3, padx=8, pady=4, bg="#ebf5fb")
        r_mode.pack(fill=tk.X)
        tk.Label(r_mode, text="🎯 快速切換案別：", font=("微軟正黑體", 10, "bold"), bg="#ebf5fb", fg="#2980b9").pack(side=tk.LEFT)
        
        def switch_to_soil():
            y, m, d = get_today_roc()
            self.f1_case_type_soil.set(True)
            self.f1_case_type_build.set(False)
            if not self.f1_case_rec_y.get():
                self.f1_case_rec_y.set(y); self.f1_case_rec_m.set(m); self.f1_case_rec_d.set(d)
            self.f1_case_rec_y2.set(""); self.f1_case_rec_m2.set(""); self.f1_case_rec_d2.set(""); self.f1_case_no_build.set("")
            self.calculate_f1_refund()
            
        def switch_to_build():
            y, m, d = get_today_roc()
            self.f1_case_type_soil.set(False)
            self.f1_case_type_build.set(True)
            if not self.f1_case_rec_y2.get():
                self.f1_case_rec_y2.set(y); self.f1_case_rec_m2.set(m); self.f1_case_rec_d2.set(d)
            self.f1_case_rec_y.set(""); self.f1_case_rec_m.set(""); self.f1_case_rec_d.set(""); self.f1_case_no_soil.set("")
            self.calculate_f1_refund()

        def clear_case_info():
            self.f1_case_type_soil.set(False)
            self.f1_case_type_build.set(False)
            self.f1_case_rec_y.set(""); self.f1_case_rec_m.set(""); self.f1_case_rec_d.set(""); self.f1_case_no_soil.set("")
            self.f1_case_rec_y2.set(""); self.f1_case_rec_m2.set(""); self.f1_case_rec_d2.set(""); self.f1_case_no_build.set("")
            self.f1_has_reject_date.set(False)
            self.f1_reject_y.set(""); self.f1_reject_m.set(""); self.f1_reject_d.set("")
            self.f1_has_survey_date.set(False)
            self.f1_survey_y.set(""); self.f1_survey_m.set(""); self.f1_survey_d.set("")
            self.calculate_f1_refund()

        btn_set_soil = tk.Button(r_mode, text="📌 草土字（土地案件）", font=("微軟正黑體", 9, "bold"), bg="#3498db", fg="white", 
                                 relief="flat", padx=8, pady=2, command=switch_to_soil)
        btn_set_soil.pack(side=tk.LEFT, padx=5)

        btn_set_build = tk.Button(r_mode, text="🏢 草建字（建物案件）", font=("微軟正黑體", 9, "bold"), bg="#9b59b6", fg="white", 
                                  relief="flat", padx=8, pady=2, command=switch_to_build)
        btn_set_build.pack(side=tk.LEFT, padx=5)

        btn_clr_case = tk.Button(r_mode, text="↺ 全部留白", font=("微軟正黑體", 9), bg="#f1f2f6", fg="#57606f", 
                                 relief="groove", padx=6, pady=2, command=clear_case_info)
        btn_clr_case.pack(side=tk.LEFT, padx=10)

        def on_toggle_soil():
            if self.f1_case_type_soil.get():
                y, m, d = get_today_roc()
                if not self.f1_case_rec_y.get():
                    self.f1_case_rec_y.set(y); self.f1_case_rec_m.set(m); self.f1_case_rec_d.set(d)
            else:
                self.f1_case_rec_y.set(""); self.f1_case_rec_m.set(""); self.f1_case_rec_d.set(""); self.f1_case_no_soil.set("")
            self.calculate_f1_refund()

        def on_toggle_build():
            if self.f1_case_type_build.get():
                y, m, d = get_today_roc()
                if not self.f1_case_rec_y2.get():
                    self.f1_case_rec_y2.set(y); self.f1_case_rec_m2.set(m); self.f1_case_rec_d2.set(d)
            else:
                self.f1_case_rec_y2.set(""); self.f1_case_rec_m2.set(""); self.f1_case_rec_d2.set(""); self.f1_case_no_build.set("")
            self.calculate_f1_refund()

        r_c1 = tk.Frame(sec3, padx=8, pady=3)
        r_c1.pack(fill=tk.X)
        ttk.Checkbutton(r_c1, text="草土字：", variable=self.f1_case_type_soil, command=on_toggle_soil).pack(side=tk.LEFT)
        e_y1 = ttk.Entry(r_c1, textvariable=self.f1_case_rec_y, width=4)
        e_y1.pack(side=tk.LEFT)
        e_y1.bind("<KeyRelease>", lambda ev: [self.generate_f1_desc(), self.refresh_preview()])
        tk.Label(r_c1, text="年").pack(side=tk.LEFT)
        e_m1 = ttk.Entry(r_c1, textvariable=self.f1_case_rec_m, width=3)
        e_m1.pack(side=tk.LEFT)
        e_m1.bind("<KeyRelease>", lambda ev: [self.generate_f1_desc(), self.refresh_preview()])
        tk.Label(r_c1, text="月").pack(side=tk.LEFT)
        e_d1 = ttk.Entry(r_c1, textvariable=self.f1_case_rec_d, width=3)
        e_d1.pack(side=tk.LEFT)
        e_d1.bind("<KeyRelease>", lambda ev: [self.generate_f1_desc(), self.refresh_preview()])
        tk.Label(r_c1, text="日草土字第").pack(side=tk.LEFT)
        e_no1 = ttk.Entry(r_c1, textvariable=self.f1_case_no_soil, width=10)
        e_no1.pack(side=tk.LEFT)
        e_no1.bind("<KeyRelease>", lambda ev: [self.generate_f1_desc(), self.refresh_preview()])
        tk.Label(r_c1, text="號").pack(side=tk.LEFT)

        r_c2 = tk.Frame(sec3, padx=8, pady=3)
        r_c2.pack(fill=tk.X)
        ttk.Checkbutton(r_c2, text="草建字：", variable=self.f1_case_type_build, command=on_toggle_build).pack(side=tk.LEFT)
        e_y2 = ttk.Entry(r_c2, textvariable=self.f1_case_rec_y2, width=4)
        e_y2.pack(side=tk.LEFT)
        e_y2.bind("<KeyRelease>", lambda ev: [self.generate_f1_desc(), self.refresh_preview()])
        tk.Label(r_c2, text="年").pack(side=tk.LEFT)
        e_m2 = ttk.Entry(r_c2, textvariable=self.f1_case_rec_m2, width=3)
        e_m2.pack(side=tk.LEFT)
        e_m2.bind("<KeyRelease>", lambda ev: [self.generate_f1_desc(), self.refresh_preview()])
        tk.Label(r_c2, text="月").pack(side=tk.LEFT)
        e_d2 = ttk.Entry(r_c2, textvariable=self.f1_case_rec_d2, width=3)
        e_d2.pack(side=tk.LEFT)
        e_d2.bind("<KeyRelease>", lambda ev: [self.generate_f1_desc(), self.refresh_preview()])
        tk.Label(r_c2, text="日草建字第").pack(side=tk.LEFT)
        e_no2 = ttk.Entry(r_c2, textvariable=self.f1_case_no_build, width=10)
        e_no2.pack(side=tk.LEFT)
        e_no2.bind("<KeyRelease>", lambda ev: [self.generate_f1_desc(), self.refresh_preview()])
        tk.Label(r_c2, text="號").pack(side=tk.LEFT)

        def on_toggle_reject():
            if self.f1_has_reject_date.get():
                y, m, d = get_today_roc()
                if not self.f1_reject_y.get():
                    self.f1_reject_y.set(y); self.f1_reject_m.set(m); self.f1_reject_d.set(d)
            else:
                self.f1_reject_y.set(""); self.f1_reject_m.set(""); self.f1_reject_d.set("")
            self.refresh_preview()

        def on_toggle_survey():
            if self.f1_has_survey_date.get():
                y, m, d = get_today_roc()
                if not self.f1_survey_y.get():
                    self.f1_survey_y.set(y); self.f1_survey_m.set(m); self.f1_survey_d.set(d)
            else:
                self.f1_survey_y.set(""); self.f1_survey_m.set(""); self.f1_survey_d.set("")
            self.refresh_preview()

        r_c3 = tk.Frame(sec3, padx=8, pady=4)
        r_c3.pack(fill=tk.X)
        ttk.Checkbutton(r_c3, text="駁(撤)回日期：", variable=self.f1_has_reject_date, command=on_toggle_reject).pack(side=tk.LEFT)
        ttk.Entry(r_c3, textvariable=self.f1_reject_y, width=4).pack(side=tk.LEFT)
        tk.Label(r_c3, text="年").pack(side=tk.LEFT)
        ttk.Entry(r_c3, textvariable=self.f1_reject_m, width=3).pack(side=tk.LEFT)
        tk.Label(r_c3, text="月").pack(side=tk.LEFT)
        ttk.Entry(r_c3, textvariable=self.f1_reject_d, width=3).pack(side=tk.LEFT)
        tk.Label(r_c3, text="日").pack(side=tk.LEFT)

        ttk.Checkbutton(r_c3, text="已現場施測：", variable=self.f1_has_survey_date, command=on_toggle_survey).pack(side=tk.LEFT, padx=(12, 0))
        ttk.Entry(r_c3, textvariable=self.f1_survey_y, width=4).pack(side=tk.LEFT)
        tk.Label(r_c3, text="年").pack(side=tk.LEFT)
        ttk.Entry(r_c3, textvariable=self.f1_survey_m, width=3).pack(side=tk.LEFT)
        tk.Label(r_c3, text="月").pack(side=tk.LEFT)
        ttk.Entry(r_c3, textvariable=self.f1_survey_d, width=3).pack(side=tk.LEFT)
        tk.Label(r_c3, text="日").pack(side=tk.LEFT)

        sec4 = ttk.LabelFrame(f, text="【規費退還計算（原繳金額 － 扣除費用 ＝ 得退款費用）】")
        sec4.pack(fill=tk.X, pady=5)
        
        # 頂部計算列：原繳金額 - 扣除已支出費用 = 得退款費用
        r_calc = tk.Frame(sec4, padx=8, pady=6, bg="#fcf3cf")
        r_calc.pack(fill=tk.X)
        
        tk.Label(r_calc, text="💵 原繳金額：", font=("微軟正黑體", 10, "bold"), bg="#fcf3cf").pack(side=tk.LEFT)
        e_paid = ttk.Entry(r_calc, textvariable=self.f1_calc_paid, width=8, font=("微軟正黑體", 10))
        e_paid.pack(side=tk.LEFT, padx=2)
        tk.Label(r_calc, text="元   ➖   扣除已支出費用：", font=("微軟正黑體", 10, "bold"), bg="#fcf3cf").pack(side=tk.LEFT)
        e_ded = ttk.Entry(r_calc, textvariable=self.f1_calc_deduct, width=6, font=("微軟正黑體", 10))
        e_ded.pack(side=tk.LEFT, padx=2)
        btn_800 = tk.Button(r_calc, text="帶入800", font=("微軟正黑體", 8), bg="#ffffff", fg="#2c3e50", 
                            relief="groove", padx=3, pady=1, command=lambda: self.f1_calc_deduct.set("800"))
        btn_800.pack(side=tk.LEFT, padx=2)
        tk.Label(r_calc, text="元   🟰   ", font=("微軟正黑體", 10, "bold"), bg="#fcf3cf").pack(side=tk.LEFT)
        tk.Label(r_calc, text="💰 得退款費用：新臺幣", font=("微軟正黑體", 11, "bold"), fg="#b7950b", bg="#fcf3cf").pack(side=tk.LEFT)
        tk.Label(r_calc, textvariable=self.f1_total_refund, font=("微軟正黑體", 13, "bold"), fg="#c0392b", bg="#fcf3cf").pack(side=tk.LEFT, padx=2)
        tk.Label(r_calc, text="元整", font=("微軟正黑體", 11, "bold"), fg="#b7950b", bg="#fcf3cf").pack(side=tk.LEFT)

        def clear_f1_fees():
            self.f1_calc_paid.set("")
            self.f1_calc_deduct.set("")
            self.f1_total_refund.set("")
            for v in [self.f1_reg_fee, self.f1_land_survey_fee, self.f1_supply_fee,
                      self.f1_cert_fee, self.f1_build_survey_fee, self.f1_fine_fee, self.f1_other_fee]:
                v.set("")
            self.generate_f1_desc()
            self.refresh_preview()
            
        btn_clr_fee = tk.Button(r_calc, text="↺ 費用留白", font=("微軟正黑體", 8), bg="#f1f2f6", fg="#57606f", 
                                relief="groove", padx=4, pady=1, command=clear_f1_fees)
        btn_clr_fee.pack(side=tk.RIGHT, padx=5)
        
        grid_f = tk.Frame(sec4, padx=8, pady=4)
        grid_f.pack(fill=tk.X)
        tk.Label(grid_f, text="退還種類明細（自動同步主科目，亦可手動微調）：", font=("微軟正黑體", 9, "bold"), fg="#7f8c8d").grid(row=0, column=0, columnspan=6, sticky="w", pady=(2, 4))
        
        items = [
            ("登記費：", self.f1_reg_fee, 1, 0),
            ("土地複丈費：", self.f1_land_survey_fee, 1, 2),
            ("土地界標供應費：", self.f1_supply_fee, 1, 4),
            ("書狀費：", self.f1_cert_fee, 2, 0),
            ("建物測量費：", self.f1_build_survey_fee, 2, 2),
            ("罰鍰：", self.f1_fine_fee, 2, 4),
            ("其他：", self.f1_other_fee, 3, 0),
        ]
        for lbl, var, r, c in items:
            tk.Label(grid_f, text=lbl, font=("微軟正黑體", 9)).grid(row=r, column=c, sticky="e", padx=2, pady=2)
            e = ttk.Entry(grid_f, textvariable=var, width=9)
            e.grid(row=r, column=c+1, sticky="w", padx=2, pady=2)
            e.bind("<KeyRelease>", lambda ev: self.on_f1_fee_item_changed())

        sec5 = ttk.LabelFrame(f, text="【退還方式與附繳證件（預設全空白，由本人填寫）】")
        sec5.pack(fill=tk.X, pady=5)
        
        r_pay = tk.Frame(sec5, padx=8, pady=3)
        r_pay.pack(fill=tk.X)
        tk.Label(r_pay, text="退還方式：").pack(side=tk.LEFT)
        ttk.Checkbutton(r_pay, text="領取現金", variable=self.f1_pay_cash, command=self.refresh_preview).pack(side=tk.LEFT, padx=5)
        ttk.Checkbutton(r_pay, text="領取支票", variable=self.f1_pay_check, command=self.refresh_preview).pack(side=tk.LEFT, padx=5)
        ttk.Checkbutton(r_pay, text="支票郵寄", variable=self.f1_check_mail, command=self.refresh_preview).pack(side=tk.LEFT, padx=3)
        ttk.Checkbutton(r_pay, text="親自領取", variable=self.f1_check_self, command=self.refresh_preview).pack(side=tk.LEFT, padx=3)
        
        def clear_f1_pay():
            self.f1_pay_cash.set(False)
            self.f1_pay_check.set(False)
            self.f1_check_mail.set(False)
            self.f1_check_self.set(False)
            self.refresh_preview()
            
        tk.Button(r_pay, text="↺ 全部留白", font=("微軟正黑體", 8), bg="#f1f2f6", fg="#57606f", 
                  relief="groove", padx=4, pady=1, command=clear_f1_pay).pack(side=tk.LEFT, padx=10)

        r_doc = tk.Frame(sec5, padx=8, pady=3)
        r_doc.pack(fill=tk.X)
        tk.Label(r_doc, text="附繳證件：").pack(side=tk.LEFT)
        ttk.Checkbutton(r_doc, text="收據正本", variable=self.f1_doc_receipt, command=self.refresh_preview).pack(side=tk.LEFT, padx=3)
        ttk.Entry(r_doc, textvariable=self.f1_receipt_count, width=3).pack(side=tk.LEFT)
        tk.Label(r_doc, text="張").pack(side=tk.LEFT, padx=(0, 8))
        ttk.Checkbutton(r_doc, text="身分證明文件", variable=self.f1_doc_idcard, command=self.refresh_preview).pack(side=tk.LEFT, padx=3)
        ttk.Entry(r_doc, textvariable=self.f1_idcard_count, width=3).pack(side=tk.LEFT)
        tk.Label(r_doc, text="張").pack(side=tk.LEFT, padx=(0, 8))
        ttk.Checkbutton(r_doc, text="其他", variable=self.f1_doc_other, command=self.refresh_preview).pack(side=tk.LEFT)
        
        def clear_f1_doc():
            self.f1_doc_receipt.set(False)
            self.f1_receipt_count.set("")
            self.f1_doc_idcard.set(False)
            self.f1_idcard_count.set("")
            self.f1_doc_other.set(False)
            self.refresh_preview()
            
        tk.Button(r_doc, text="↺ 全部留白", font=("微軟正黑體", 8), bg="#f1f2f6", fg="#57606f", 
                  relief="groove", padx=4, pady=1, command=clear_f1_doc).pack(side=tk.LEFT, padx=10)

        sec6 = ttk.LabelFrame(f, text="【申請人（繳款人）與代理人】")
        sec6.pack(fill=tk.X, pady=5)
        
        r_a1 = tk.Frame(sec6, padx=8, pady=2)
        r_a1.pack(fill=tk.X)
        tk.Label(r_a1, text="申請人姓名：", width=10, anchor="e").pack(side=tk.LEFT)
        ttk.Entry(r_a1, textvariable=self.f1_app_name, width=12).pack(side=tk.LEFT)
        tk.Label(r_a1, text="身分證：", width=8, anchor="e").pack(side=tk.LEFT)
        ttk.Entry(r_a1, textvariable=self.f1_app_id, width=12).pack(side=tk.LEFT)
        tk.Label(r_a1, text="電話：", width=6, anchor="e").pack(side=tk.LEFT)
        ttk.Entry(r_a1, textvariable=self.f1_app_tel, width=14).pack(side=tk.LEFT)
        
        r_a2 = tk.Frame(sec6, padx=8, pady=2)
        r_a2.pack(fill=tk.X)
        tk.Label(r_a2, text="住址：", width=10, anchor="e").pack(side=tk.LEFT)
        ttk.Entry(r_a2, textvariable=self.f1_app_addr, width=48).pack(side=tk.LEFT)

        r_ag1 = tk.Frame(sec6, padx=8, pady=2)
        r_ag1.pack(fill=tk.X)
        tk.Label(r_ag1, text="代理人姓名：", width=10, anchor="e").pack(side=tk.LEFT)
        ttk.Entry(r_ag1, textvariable=self.f1_agent_name, width=12).pack(side=tk.LEFT)
        tk.Label(r_ag1, text="身分證：", width=8, anchor="e").pack(side=tk.LEFT)
        ttk.Entry(r_ag1, textvariable=self.f1_agent_id, width=12).pack(side=tk.LEFT)
        tk.Label(r_ag1, text="電話：", width=6, anchor="e").pack(side=tk.LEFT)
        ttk.Entry(r_ag1, textvariable=self.f1_agent_tel, width=14).pack(side=tk.LEFT)

        r_ag2 = tk.Frame(sec6, padx=8, pady=2)
        r_ag2.pack(fill=tk.X)
        tk.Label(r_ag2, text="委任受領：", width=10, anchor="e").pack(side=tk.LEFT)
        ttk.Radiobutton(r_ag2, text="並同意以代理人為受領人", variable=self.f1_delegate_agree, value="agree", command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(r_ag2, text="但不同意以代理人為受領人", variable=self.f1_delegate_agree, value="disagree", command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(r_ag2, text="留白未選（民眾親選）", variable=self.f1_delegate_agree, value="", command=self.refresh_preview).pack(side=tk.LEFT, padx=4)

        sec7 = ttk.LabelFrame(f, text="【說明欄內容 (第8條法規依據)】")
        sec7.pack(fill=tk.X, pady=5)
        
        r_desc = tk.Frame(sec7, padx=8, pady=4)
        r_desc.pack(fill=tk.X)
        tk.Label(r_desc, text="💡 說明文字依上方金額與案號自動生成，亦可直接修改下方文字：", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)
        btn_recalc = tk.Button(r_desc, text="⚡ 依案號與金額重新生成", font=("微軟正黑體", 9), bg="#3498db", fg="white", 
                               relief="flat", padx=6, pady=2, command=lambda: [self.generate_f1_desc(), self.refresh_preview()])
        btn_recalc.pack(side=tk.RIGHT)

        e_desc = ttk.Entry(sec7, textvariable=self.f1_desc_text, font=("微軟正黑體", 9))
        e_desc.pack(fill=tk.X, padx=8, pady=4)
        e_desc.bind("<KeyRelease>", lambda ev: self.refresh_preview())

    # =========================================================================
    # 建立表單二：改期複丈簽呈 (ss0005)
    # =========================================================================
    def create_form_template_2(self):
        f = tk.Frame(self.scrollable_form, bg=self.P["surface"], padx=10, pady=10)
        self.form_frames[3] = f

        # 1. 案件類別（單選，預設空白，無勾選時簽呈右上表格全為 □）
        sec1 = ttk.LabelFrame(f, text="【案件類別 (單選，預設空白)】")
        sec1.pack(fill=tk.X, pady=5)
        r_type = tk.Frame(sec1, padx=8, pady=4)
        r_type.pack(fill=tk.X)
        ttk.Radiobutton(r_type, text="土地複丈", variable=self.f2_case_type, value="land", command=self.refresh_preview).pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(r_type, text="建物複丈", variable=self.f2_case_type, value="build", command=self.refresh_preview).pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(r_type, text="法院囑託", variable=self.f2_case_type, value="court", command=self.refresh_preview).pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(r_type, text="其他：", variable=self.f2_case_type, value="other", command=self.refresh_preview).pack(side=tk.LEFT, padx=5)
        e_f2_oth = ttk.Entry(r_type, textvariable=self.f2_type_other_desc, width=12)
        e_f2_oth.pack(side=tk.LEFT)
        e_f2_oth.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        def clear_f2_case_type():
            self.f2_case_type.set("")
            self.f2_type_other_desc.set("")
            self.refresh_preview()

        tk.Button(r_type, text="↺ 設為空白 (無勾選)", font=("微軟正黑體", 8), bg="#f1f2f6", fg="#57606f", 
                  relief="groove", padx=4, pady=1, command=clear_f2_case_type).pack(side=tk.LEFT, padx=10)

        sec2 = ttk.LabelFrame(f, text="【原案件收件與指派複丈紀錄】")
        sec2.pack(fill=tk.X, pady=5)
        
        # 收件字別勾選 (草土字 / 草建字)
        r_rec_type = tk.Frame(sec2, padx=8, pady=3)
        r_rec_type.pack(fill=tk.X)
        tk.Label(r_rec_type, text="收件字別：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        
        def on_toggle_rec_soil():
            if self.f2_rec_soil.get():
                self.f2_rec_build.set(False)
                self.f2_rec_label_text.set("日  收件草土字第")
            else:
                self.f2_rec_label_text.set("日  收件第")
            self.refresh_preview()

        def on_toggle_rec_build():
            if self.f2_rec_build.get():
                self.f2_rec_soil.set(False)
                self.f2_rec_label_text.set("日  收件草建字第")
            else:
                self.f2_rec_label_text.set("日  收件第")
            self.refresh_preview()

        def clear_f2_rec_type():
            self.f2_rec_soil.set(False)
            self.f2_rec_build.set(False)
            self.f2_rec_label_text.set("日  收件第")
            self.refresh_preview()

        ttk.Checkbutton(r_rec_type, text="草土字", variable=self.f2_rec_soil, command=on_toggle_rec_soil).pack(side=tk.LEFT, padx=5)
        ttk.Checkbutton(r_rec_type, text="草建字", variable=self.f2_rec_build, command=on_toggle_rec_build).pack(side=tk.LEFT, padx=5)
        tk.Button(r_rec_type, text="↺ 清除字別 (空白)", font=("微軟正黑體", 8), bg="#f1f2f6", fg="#57606f", 
                  relief="groove", padx=4, pady=1, command=clear_f2_rec_type).pack(side=tk.LEFT, padx=10)

        r_rec = tk.Frame(sec2, padx=8, pady=3)
        r_rec.pack(fill=tk.X)
        tk.Label(r_rec, text="收件日期：民國", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_ry = ttk.Entry(r_rec, textvariable=self.f2_rec_y, width=4)
        e_ry.pack(side=tk.LEFT)
        e_ry.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_rec, text="年").pack(side=tk.LEFT)
        e_rm = ttk.Entry(r_rec, textvariable=self.f2_rec_m, width=3)
        e_rm.pack(side=tk.LEFT)
        e_rm.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_rec, text="月").pack(side=tk.LEFT)
        e_rd = ttk.Entry(r_rec, textvariable=self.f2_rec_d, width=3)
        e_rd.pack(side=tk.LEFT)
        e_rd.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_rec, textvariable=self.f2_rec_label_text, font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_rno = ttk.Entry(r_rec, textvariable=self.f2_rec_no, width=10)
        e_rno.pack(side=tk.LEFT)
        e_rno.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_rec, text="號案件").pack(side=tk.LEFT)

        r_sur = tk.Frame(sec2, padx=8, pady=3)
        r_sur.pack(fill=tk.X)
        tk.Label(r_sur, text="指派於：民國", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_sy = ttk.Entry(r_sur, textvariable=self.f2_sur_y, width=4)
        e_sy.pack(side=tk.LEFT)
        e_sy.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_sur, text="年").pack(side=tk.LEFT)
        e_sm = ttk.Entry(r_sur, textvariable=self.f2_sur_m, width=3)
        e_sm.pack(side=tk.LEFT)
        e_sm.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_sur, text="月").pack(side=tk.LEFT)
        e_sd = ttk.Entry(r_sur, textvariable=self.f2_sur_d, width=3)
        e_sd.pack(side=tk.LEFT)
        e_sd.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_sur, text="日  前往實地複丈").pack(side=tk.LEFT)

        sec3 = ttk.LabelFrame(f, text="【無法實地測量/作業原因 (單選)】")
        sec3.pack(fill=tk.X, pady=5)
        
        reasons_list = [
            ("因是日遇雨天，無法實地測量作業。", "rain"),
            ("因土地界址複雜，無法完成作業。", "complex"),
            ("因土地面積遼闊，無法完成作業。", "vast"),
            ("因現場有障礙物，無法完成作業。", "obstacle"),
            ("因會勘時間過長，無法完成作業。", "toolong"),
        ]
        for t, val in reasons_list:
            r_box = tk.Frame(sec3, padx=10, pady=2)
            r_box.pack(fill=tk.X)
            ttk.Radiobutton(r_box, text=t, variable=self.f2_reason, value=val, command=self.refresh_preview).pack(side=tk.LEFT)

        r_oth = tk.Frame(sec3, padx=10, pady=4)
        r_oth.pack(fill=tk.X)
        ttk.Radiobutton(r_oth, text="因自訂原因：", variable=self.f2_reason, value="other", command=self.refresh_preview).pack(side=tk.LEFT)
        e_oth = ttk.Entry(r_oth, textvariable=self.f2_r_other_desc, width=28)
        e_oth.pack(side=tk.LEFT, padx=4)
        e_oth.bind("<KeyRelease>", lambda ev: [self.f2_reason.set("other"), self.refresh_preview()])
        tk.Label(r_oth, text="，無法完成作業。").pack(side=tk.LEFT)

        def clear_f2_reason():
            self.f2_reason.set("")
            self.f2_r_other_desc.set("")
            self.refresh_preview()

        tk.Button(sec3, text="↺ 清除原因 (無勾選)", font=("微軟正黑體", 8), bg="#f1f2f6", fg="#57606f", 
                  relief="groove", padx=4, pady=1, command=clear_f2_reason).pack(anchor="w", padx=10, pady=4)

        # 3. 擬辦排件日期（預設空白，由課長填寫）
        sec4 = ttk.LabelFrame(f, text="【擬辦：另行排定複丈日期時間 (預設空白，由課長填寫)】")
        sec4.pack(fill=tk.X, pady=5)
        
        r_new = tk.Frame(sec4, padx=8, pady=4)
        r_new.pack(fill=tk.X)
        tk.Label(r_new, text="排定於：民國", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_ny = ttk.Entry(r_new, textvariable=self.f2_new_y, width=4)
        e_ny.pack(side=tk.LEFT)
        e_ny.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_new, text="年").pack(side=tk.LEFT)
        e_nm = ttk.Entry(r_new, textvariable=self.f2_new_m, width=3)
        e_nm.pack(side=tk.LEFT)
        e_nm.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_new, text="月").pack(side=tk.LEFT)
        e_nd = ttk.Entry(r_new, textvariable=self.f2_new_d, width=3)
        e_nd.pack(side=tk.LEFT)
        e_nd.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_new, text="日").pack(side=tk.LEFT, padx=3)
        
        cb_p = ttk.Combobox(r_new, textvariable=self.f2_new_period, values=["", "上", "下"], width=3, state="readonly")
        cb_p.pack(side=tk.LEFT, padx=2)
        cb_p.bind("<<ComboboxSelected>>", lambda ev: self.refresh_preview())
        tk.Label(r_new, text="午").pack(side=tk.LEFT)
        e_nh = ttk.Entry(r_new, textvariable=self.f2_new_hour, width=3)
        e_nh.pack(side=tk.LEFT, padx=2)
        e_nh.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_new, text="時。").pack(side=tk.LEFT)

        def clear_f2_new_date():
            self.f2_new_y.set("")
            self.f2_new_m.set("")
            self.f2_new_d.set("")
            self.f2_new_period.set("")
            self.f2_new_hour.set("")
            self.refresh_preview()

        tk.Button(r_new, text="↺ 設為空白 (由課長填寫)", font=("微軟正黑體", 8), bg="#f1f2f6", fg="#57606f", 
                  relief="groove", padx=4, pady=1, command=clear_f2_new_date).pack(side=tk.LEFT, padx=10)

        # 簽呈日期（簽核人員一律留空，列印後蓋印章）
        sec5 = ttk.LabelFrame(f, text="【簽呈日期 (簽核欄位一律空白，列印後蓋印章)】")
        sec5.pack(fill=tk.X, pady=5)
        
        r_sign = tk.Frame(sec5, padx=8, pady=4)
        r_sign.pack(fill=tk.X)
        tk.Label(r_sign, text="簽呈日期：民國", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_sign_y = ttk.Entry(r_sign, textvariable=self.f2_sign_y, width=4)
        e_sign_y.pack(side=tk.LEFT)
        e_sign_y.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_sign, text="年").pack(side=tk.LEFT)
        e_sign_m = ttk.Entry(r_sign, textvariable=self.f2_sign_m, width=3)
        e_sign_m.pack(side=tk.LEFT)
        e_sign_m.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_sign, text="月").pack(side=tk.LEFT)
        e_sign_d = ttk.Entry(r_sign, textvariable=self.f2_sign_d, width=3)
        e_sign_d.pack(side=tk.LEFT)
        e_sign_d.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_sign, text="日").pack(side=tk.LEFT)
        
        tk.Label(r_sign, text="💡 測量員、課長、秘書、主任等簽核欄位依規定一律空白，列印後直接蓋印章。", 
                 font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT, padx=15)

    # =========================================================================
    # 建立表單三：南投縣草屯地政事務所溢繳地政規費退還簽辦單 (10 欄表格)
    # =========================================================================
    def create_form_template_3(self):
        f = tk.Frame(self.scrollable_form, bg=self.P["surface"], padx=10, pady=10)
        self.form_frames[2] = f

        # 1. 申請案號與人員
        sec1 = ttk.LabelFrame(f, text="【機關標題、申請案號與人員】")
        sec1.pack(fill=tk.X, pady=5)
        
        r_ag = tk.Frame(sec1, padx=8, pady=3)
        r_ag.pack(fill=tk.X)
        tk.Label(r_ag, text="機關名稱：", font=("微軟正黑體", 9, "bold")).pack(side=tk.LEFT)
        e_ag = ttk.Entry(r_ag, textvariable=self.f3_agency, width=26)
        e_ag.pack(side=tk.LEFT, padx=3)
        e_ag.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_ag, text="（簽辦單標題機關，預設：南投縣草屯地政事務所，可自由修改）", font=("微軟正黑體", 8), fg="#7f8c8d").pack(side=tk.LEFT, padx=5)

        r_mode = tk.Frame(sec1, padx=8, pady=3, bg="#ebf5fb")
        r_mode.pack(fill=tk.X)
        tk.Label(r_mode, text="🎯 案別切換：", font=("微軟正黑體", 9, "bold"), bg="#ebf5fb", fg="#2980b9").pack(side=tk.LEFT)
        def set_f3_soil():
            self.f3_case_word.set("草土")
            self.f3_doc_type_sur.set(True)
            self.f3_doc_type_bld.set(False)
            if self.f3_refund_fee.get().strip().isdigit():
                self.f3_land_survey_fee.set(self.f3_refund_fee.get().strip())
                self.f3_build_survey_fee.set("")
            self.refresh_preview()
        def set_f3_build():
            self.f3_case_word.set("草建")
            self.f3_doc_type_sur.set(False)
            self.f3_doc_type_bld.set(True)
            if self.f3_refund_fee.get().strip().isdigit():
                self.f3_build_survey_fee.set(self.f3_refund_fee.get().strip())
                self.f3_land_survey_fee.set("")
            self.refresh_preview()
        def clear_f3_applicant():
            self.f3_apply_y.set("")
            self.f3_apply_m.set("")
            self.f3_apply_d.set("")
            self.f3_case_no.set("")
            self.f3_payer.set("")
            self.f3_agent.set("")
            self.f3_sub_agent.set("")
            self.f3_rec_word.set("")
            self.f3_rec_no.set("")
            self.refresh_preview()

        tk.Button(r_mode, text="草土字 (土地複丈)", font=("微軟正黑體", 8, "bold"), bg="#3498db", fg="white", relief="flat", command=set_f3_soil).pack(side=tk.LEFT, padx=3)
        tk.Button(r_mode, text="草建字 (建物測量)", font=("微軟正黑體", 8, "bold"), bg="#9b59b6", fg="white", relief="flat", command=set_f3_build).pack(side=tk.LEFT, padx=3)
        tk.Button(r_mode, text="↺ 案號人員全留白", font=("微軟正黑體", 8), bg="#334155", fg=self.P["text"], relief="flat", command=clear_f3_applicant).pack(side=tk.LEFT, padx=6)

        r1 = tk.Frame(sec1, padx=8, pady=3)
        r1.pack(fill=tk.X)
        tk.Label(r1, text="收件日期：民國").pack(side=tk.LEFT)
        e_ay = ttk.Entry(r1, textvariable=self.f3_apply_y, width=4)
        e_ay.pack(side=tk.LEFT)
        e_ay.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r1, text="年").pack(side=tk.LEFT)
        e_am = ttk.Entry(r1, textvariable=self.f3_apply_m, width=3)
        e_am.pack(side=tk.LEFT)
        e_am.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r1, text="月").pack(side=tk.LEFT)
        e_ad = ttk.Entry(r1, textvariable=self.f3_apply_d, width=3)
        e_ad.pack(side=tk.LEFT)
        e_ad.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r1, text="日  字別：").pack(side=tk.LEFT, padx=(5, 0))
        cb_w = ttk.Combobox(r1, textvariable=self.f3_case_word, values=["草土", "草建"], width=5, state="readonly")
        cb_w.pack(side=tk.LEFT)
        cb_w.bind("<<ComboboxSelected>>", lambda ev: self.refresh_preview())
        tk.Label(r1, text="字第").pack(side=tk.LEFT)
        e_cno = ttk.Entry(r1, textvariable=self.f3_case_no, width=10)
        e_cno.pack(side=tk.LEFT)
        e_cno.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r1, text="號").pack(side=tk.LEFT)

        r2 = tk.Frame(sec1, padx=8, pady=3)
        r2.pack(fill=tk.X)
        tk.Label(r2, text="繳款人：").pack(side=tk.LEFT)
        e_p = ttk.Entry(r2, textvariable=self.f3_payer, width=10)
        e_p.pack(side=tk.LEFT, padx=3)
        e_p.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r2, text="代理人：").pack(side=tk.LEFT, padx=(5, 0))
        e_a = ttk.Entry(r2, textvariable=self.f3_agent, width=10)
        e_a.pack(side=tk.LEFT, padx=3)
        e_a.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r2, text="複代理人：").pack(side=tk.LEFT, padx=(5, 0))
        e_sa = ttk.Entry(r2, textvariable=self.f3_sub_agent, width=10)
        e_sa.pack(side=tk.LEFT, padx=3)
        e_sa.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        r3 = tk.Frame(sec1, padx=8, pady=3)
        r3.pack(fill=tk.X)
        tk.Label(r3, text="規費收據號碼：").pack(side=tk.LEFT)
        e_rw = ttk.Entry(r3, textvariable=self.f3_rec_word, width=6)
        e_rw.pack(side=tk.LEFT, padx=2)
        e_rw.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r3, text="字第").pack(side=tk.LEFT)
        e_rno = ttk.Entry(r3, textvariable=self.f3_rec_no, width=12)
        e_rno.pack(side=tk.LEFT, padx=2)
        e_rno.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r3, text="號").pack(side=tk.LEFT)

        # 2. 退還種類與金額 (比照退費申請書試算機制)
        sec2 = ttk.LabelFrame(f, text="【退還種類與金額（含試算功能，重點放大 14pt 置中）】")
        sec2.pack(fill=tk.X, pady=5)

        # 試算控制區
        r_calc = tk.Frame(sec2, padx=8, pady=5, bg="#e8f4f8")
        r_calc.pack(fill=tk.X)
        tk.Label(r_calc, text="🧮 退費試算：原繳金額", font=("微軟正黑體", 9, "bold"), bg="#e8f4f8", fg="#2980b9").pack(side=tk.LEFT)
        e_pcalc = ttk.Entry(r_calc, textvariable=self.f3_calc_paid, width=8)
        e_pcalc.pack(side=tk.LEFT, padx=2)
        e_pcalc.bind("<KeyRelease>", lambda ev: self.calculate_f3_refund())
        tk.Label(r_calc, text="元  - 扣除已支出費用", font=("微軟正黑體", 9), bg="#e8f4f8").pack(side=tk.LEFT)
        e_dcalc = ttk.Entry(r_calc, textvariable=self.f3_calc_deduct, width=6)
        e_dcalc.pack(side=tk.LEFT, padx=2)
        e_dcalc.bind("<KeyRelease>", lambda ev: self.calculate_f3_refund())
        tk.Label(r_calc, text="元", font=("微軟正黑體", 9), bg="#e8f4f8").pack(side=tk.LEFT)
        
        def set_f3_deduct_800():
            self.f3_calc_deduct.set("800")
            self.calculate_f3_refund()
        def clear_f3_fees():
            self._updating_f3_fees = True
            try:
                self.f3_calc_paid.set("")
                self.f3_calc_deduct.set("")
                self.f3_reg_fee.set("")
                self.f3_cert_fee.set("")
                self.f3_reg_fine_fee.set("")
                self.f3_land_survey_fee.set("")
                self.f3_build_survey_fee.set("")
                self.f3_fine_fee.set("")
                self.f3_other_fee.set("")
                self.f3_refund_fee.set("")
            finally:
                self._updating_f3_fees = False
            self.refresh_preview()

        tk.Button(r_calc, text="設扣除800", font=("微軟正黑體", 8, "bold"), bg="#f39c12", fg="white", relief="flat", command=set_f3_deduct_800).pack(side=tk.LEFT, padx=4)
        tk.Button(r_calc, text="↺ 金額全清空 (民眾自填)", font=("微軟正黑體", 8), bg="#334155", fg=self.P["text"], relief="flat", command=clear_f3_fees).pack(side=tk.LEFT, padx=4)
        
        g_f3 = tk.Frame(sec2, padx=8, pady=4)
        g_f3.pack(fill=tk.X)
        # 與公文簽辦單 3 行版面嚴格對齊
        items3 = [
            ("登記費：", self.f3_reg_fee, 0, 0),
            ("書狀費：", self.f3_cert_fee, 0, 2),
            ("登記費罰鍰：", self.f3_reg_fine_fee, 1, 0),
            ("土地複丈費：", self.f3_land_survey_fee, 1, 2),
            ("建物測量費：", self.f3_build_survey_fee, 2, 0),
            ("罰鍰：", self.f3_fine_fee, 2, 2),
            ("其他：", self.f3_other_fee, 2, 4),
        ]
        for lbl, var, r, c in items3:
            tk.Label(g_f3, text=lbl, font=("微軟正黑體", 9)).grid(row=r, column=c, sticky="e", padx=2, pady=2)
            e = ttk.Entry(g_f3, textvariable=var, width=9)
            e.grid(row=r, column=c+1, sticky="w", padx=2, pady=2)
            e.bind("<KeyRelease>", lambda ev: self.on_f3_fee_item_changed())

        r_tot3 = tk.Frame(sec2, padx=8, pady=6, bg="#e8f8f5")
        r_tot3.pack(fill=tk.X)
        tk.Label(r_tot3, text="💰 核定退還規費總額：新臺幣", font=("微軟正黑體", 11, "bold"), fg="#16a085", bg="#e8f8f5").pack(side=tk.LEFT)
        tk.Label(r_tot3, textvariable=self.f3_refund_fee, font=("微軟正黑體", 13, "bold"), fg="#c0392b", bg="#e8f8f5").pack(side=tk.LEFT, padx=5)
        tk.Label(r_tot3, text="元整  【Word 產製將自動放大為 14pt 粗體置中】", font=("微軟正黑體", 9, "bold"), fg="#16a085", bg="#e8f8f5").pack(side=tk.LEFT)

        # 3. 檢送申請書與收據第二聯 (預設全部空白未勾選，份數空白)
        sec3 = ttk.LabelFrame(f, text="【檢送文件（原申請書及規費收據影本，預設空白）】")
        sec3.pack(fill=tk.X, pady=5)
        
        r_docs = tk.Frame(sec3, padx=8, pady=3)
        r_docs.pack(fill=tk.X)
        ttk.Checkbutton(r_docs, text="土地登記", variable=self.f3_doc_type_reg, command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        ttk.Checkbutton(r_docs, text="土地複丈", variable=self.f3_doc_type_sur, command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        ttk.Checkbutton(r_docs, text="建物測量", variable=self.f3_doc_type_bld, command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        ttk.Checkbutton(r_docs, text="其他", variable=self.f3_doc_type_oth, command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        
        tk.Label(r_docs, text="檢送影本份數：").pack(side=tk.LEFT, padx=(10, 0))
        e_copy = ttk.Entry(r_docs, textvariable=self.f3_copy_count, width=4)
        e_copy.pack(side=tk.LEFT)
        e_copy.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_docs, text="份").pack(side=tk.LEFT)

        def clear_f3_docs():
            self.f3_doc_type_reg.set(False)
            self.f3_doc_type_sur.set(False)
            self.f3_doc_type_bld.set(False)
            self.f3_doc_type_oth.set(False)
            self.f3_copy_count.set("")
            self.refresh_preview()

        tk.Button(r_docs, text="↺ 全部留白", font=("微軟正黑體", 8), bg="#334155", fg=self.P["text"], relief="flat", command=clear_f3_docs).pack(side=tk.LEFT, padx=8)

        # 4. 退還方式與委任 (預設全空白留給民眾填寫)
        sec4 = ttk.LabelFrame(f, text="【退還方式、委任關係與具領（預設全空白，留給民眾親勾親簽）】")
        sec4.pack(fill=tk.X, pady=5)
        
        r_p3 = tk.Frame(sec4, padx=8, pady=3)
        r_p3.pack(fill=tk.X)
        tk.Label(r_p3, text="退還方式：").pack(side=tk.LEFT)
        ttk.Checkbutton(r_p3, text="領取現金", variable=self.f3_pay_cash, command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        ttk.Checkbutton(r_p3, text="領取支票", variable=self.f3_pay_check, command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        ttk.Checkbutton(r_p3, text="支票郵寄", variable=self.f3_check_mail, command=self.refresh_preview).pack(side=tk.LEFT, padx=2)
        ttk.Checkbutton(r_p3, text="親自領取", variable=self.f3_check_self, command=self.refresh_preview).pack(side=tk.LEFT, padx=2)
        
        def clear_f3_pay():
            self.f3_pay_cash.set(False)
            self.f3_pay_check.set(False)
            self.f3_check_mail.set(False)
            self.f3_check_self.set(False)
            self.refresh_preview()
        tk.Button(r_p3, text="↺ 留白由民眾親勾", font=("微軟正黑體", 8), bg="#334155", fg=self.P["text"], relief="flat", command=clear_f3_pay).pack(side=tk.LEFT, padx=5)

        r_v3 = tk.Frame(sec4, padx=8, pady=3)
        r_v3.pack(fill=tk.X)
        tk.Label(r_v3, text="委任受領：").pack(side=tk.LEFT)
        ttk.Radiobutton(r_v3, text="並同意以代理人為受領人", variable=self.f3_delegate_agree, value="agree", command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(r_v3, text="但不同意以代理人為受領人", variable=self.f3_delegate_agree, value="disagree", command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(r_v3, text="留白未選（民眾親選）", variable=self.f3_delegate_agree, value="", command=self.refresh_preview).pack(side=tk.LEFT, padx=4)

        r_rec3 = tk.Frame(sec4, padx=8, pady=3)
        r_rec3.pack(fill=tk.X)
        tk.Label(r_rec3, text="具領人姓名：").pack(side=tk.LEFT)
        e_recv = ttk.Entry(r_rec3, textvariable=self.f3_receiver, width=12)
        e_recv.pack(side=tk.LEFT, padx=5)
        e_recv.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_rec3, text="💡 預設空白，由受領人現場親自具領簽名。", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT, padx=5)

        # 5. 備註與退費通知 (簽核人員一律空白，列印後蓋章)
        sec5 = ttk.LabelFrame(f, text="【備註與退費通知（簽核人員無需輸入，列印後蓋印章）】")
        sec5.pack(fill=tk.X, pady=5)
        
        r_n3 = tk.Frame(sec5, padx=8, pady=3)
        r_n3.pack(fill=tk.X)
        tk.Label(r_n3, text="備註說明：").pack(side=tk.LEFT)
        e_nt = ttk.Entry(r_n3, textvariable=self.f3_note, width=50)
        e_nt.pack(side=tk.LEFT, padx=5)
        e_nt.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        r_notif = tk.Frame(sec5, padx=8, pady=3)
        r_notif.pack(fill=tk.X)
        tk.Label(r_notif, text="退費通知：").pack(side=tk.LEFT)
        ttk.Checkbutton(r_notif, text="電話通知", variable=self.f3_notify_by_phone, command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        ttk.Checkbutton(r_notif, text="發文通知", variable=self.f3_notify_by_doc, command=self.refresh_preview).pack(side=tk.LEFT, padx=4)
        tk.Label(r_notif, text="通知人員：").pack(side=tk.LEFT, padx=(8, 0))
        e_np = ttk.Entry(r_notif, textvariable=self.f3_notify_person, width=8)
        e_np.pack(side=tk.LEFT, padx=2)
        e_np.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_notif, text="通知日期：").pack(side=tk.LEFT, padx=(5, 0))
        e_nd = ttk.Entry(r_notif, textvariable=self.f3_notify_date, width=12)
        e_nd.pack(side=tk.LEFT, padx=2)
        e_nd.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_notif, text="💡 第二課承辦、決行、會辦、退費等簽核人員一律留白紙本蓋章。", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT, padx=5)

    # =========================================================================
    # 建立表單五：建物檢查表 (新成屋三維圖資檢查表)
    # =========================================================================
    def create_form_template_5(self):
        f = tk.Frame(self.scrollable_form, bg=self.P["surface"], padx=10, pady=10)
        self.form_frames[4] = f

        # 1. 機關標題與填表日期
        sec1 = ttk.LabelFrame(f, text="【機關標題與填表日期】")
        sec1.pack(fill=tk.X, pady=5)

        r_title = tk.Frame(sec1, padx=8, pady=4)
        r_title.pack(fill=tk.X)
        tk.Label(r_title, text="機關名稱：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_title = ttk.Entry(r_title, textvariable=self.f5_agency, width=26)
        e_title.pack(side=tk.LEFT, padx=5)
        e_title.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        tk.Label(r_title, text="年度：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(10, 0))
        e_yr = ttk.Entry(r_title, textvariable=self.f5_year, width=6)
        e_yr.pack(side=tk.LEFT, padx=5)
        e_yr.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_title, text="年度", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        r_dt = tk.Frame(sec1, padx=8, pady=4)
        r_dt.pack(fill=tk.X)
        tk.Label(r_dt, text="填表日期：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        tk.Label(r_dt, text="民國").pack(side=tk.LEFT, padx=(5, 2))
        e_dy = ttk.Entry(r_dt, textvariable=self.f5_date_y, width=5)
        e_dy.pack(side=tk.LEFT, padx=2)
        e_dy.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_dt, text="年").pack(side=tk.LEFT)

        e_dm = ttk.Entry(r_dt, textvariable=self.f5_date_m, width=4)
        e_dm.pack(side=tk.LEFT, padx=2)
        e_dm.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_dt, text="月").pack(side=tk.LEFT)

        e_dd = ttk.Entry(r_dt, textvariable=self.f5_date_d, width=4)
        e_dd.pack(side=tk.LEFT, padx=2)
        e_dd.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_dt, text="日").pack(side=tk.LEFT)

        tk.Button(r_dt, text="📅 設為今天", font=("微軟正黑體", 8), bg="#3498db", fg="white", relief="flat",
                  command=lambda: [self.f5_date_y.set(get_today_roc()[0]), self.f5_date_m.set(get_today_roc()[1]), self.f5_date_d.set(get_today_roc()[2]), self.refresh_preview()]).pack(side=tk.LEFT, padx=8)

        # 2. 案況基本資訊
        sec2 = ttk.LabelFrame(f, text="【收件案號與地段資訊】")
        sec2.pack(fill=tk.X, pady=5)

        r_case = tk.Frame(sec2, padx=8, pady=4)
        r_case.pack(fill=tk.X)
        tk.Label(r_case, text="收件案號：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_cy = ttk.Entry(r_case, textvariable=self.f5_case_y, width=5)
        e_cy.pack(side=tk.LEFT, padx=2)
        e_cy.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_case, text="年").pack(side=tk.LEFT)

        self.f5_case_word.set("草建")
        tk.Label(r_case, text="草建字第", font=("微軟正黑體", 10, "bold"), fg="#2c3e50").pack(side=tk.LEFT, padx=4)

        e_cn = ttk.Entry(r_case, textvariable=self.f5_case_no, width=12)
        e_cn.pack(side=tk.LEFT, padx=2)
        e_cn.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_case, text="號 (建物標示圖案件請填寫流水編)", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT, padx=4)

        r_loc = tk.Frame(sec2, padx=8, pady=4)
        r_loc.pack(fill=tk.X)
        tk.Label(r_loc, text="地　　段：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_sec = ttk.Entry(r_loc, textvariable=self.f5_section, width=14)
        e_sec.pack(side=tk.LEFT, padx=5)
        e_sec.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        tk.Label(r_loc, text="棟數：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(15, 0))
        e_bc = ttk.Entry(r_loc, textvariable=self.f5_building_count, width=5)
        e_bc.pack(side=tk.LEFT, padx=2)
        e_bc.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        tk.Label(r_loc, text="建號數：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(15, 0))
        e_nc = ttk.Entry(r_loc, textvariable=self.f5_number_count, width=5)
        e_nc.pack(side=tk.LEFT, padx=2)
        e_nc.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        # 3. 向量檔檢附狀態
        sec3 = ttk.LabelFrame(f, text="【向量檔檢附狀態 (第282條之2及第282條之3)】")
        sec3.pack(fill=tk.X, pady=5)

        r_vec = tk.Frame(sec3, padx=8, pady=4)
        r_vec.pack(fill=tk.X)
        tk.Label(r_vec, text="是否檢附向量檔：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        vec_frame = tk.Frame(r_vec)
        vec_frame.pack(side=tk.LEFT, padx=5)
        rb0 = ttk.Radiobutton(vec_frame, text="□是□否 (空白未勾選)", value="", variable=self.f5_has_vector, command=self.refresh_preview)
        rb0.pack(side=tk.LEFT, padx=4)
        rb1 = ttk.Radiobutton(vec_frame, text="■是□否 (已檢附)", value="yes", variable=self.f5_has_vector, command=self.refresh_preview)
        rb1.pack(side=tk.LEFT, padx=4)
        rb2 = ttk.Radiobutton(vec_frame, text="□是■否 (未檢附)", value="no", variable=self.f5_has_vector, command=self.refresh_preview)
        rb2.pack(side=tk.LEFT, padx=4)

        r_draw = tk.Frame(sec3, padx=8, pady=4)
        r_draw.pack(fill=tk.X)
        tk.Label(r_draw, text="未檢附向量檔自行繪製完成日期：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_draw = ttk.Entry(r_draw, textvariable=self.f5_draw_date, width=20)
        e_draw.pack(side=tk.LEFT, padx=5)
        e_draw.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_draw, text="（若有檢附向量檔則留白）", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        # 4. 檢查內容
        sec4 = ttk.LabelFrame(f, text="【檢查內容 (5項檢核，預設全部合格)】")
        sec4.pack(fill=tk.X, pady=5)

        r_btns = tk.Frame(sec4, padx=8, pady=2)
        r_btns.pack(fill=tk.X)
        def _set_all_chk(val):
            self.f5_chk1.set(val)
            self.f5_chk2.set(val)
            self.f5_chk3.set(val)
            self.f5_chk4.set(val)
            self.f5_chk5.set(val)
            self.refresh_preview()
        tk.Button(r_btns, text="✔ 全部合格 (■是)", font=("微軟正黑體", 8), bg="#27ae60", fg="white", relief="flat", command=lambda: _set_all_chk(True)).pack(side=tk.LEFT, padx=2)
        tk.Button(r_btns, text="✘ 全部不合格 (■否)", font=("微軟正黑體", 8), bg="#e74c3c", fg="white", relief="flat", command=lambda: _set_all_chk(False)).pack(side=tk.LEFT, padx=5)
        tk.Label(r_btns, text="💡 勾選代表合格 (■是□否)，未勾選代表不合格 (□是■否)。", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT, padx=5)

        chk_list = [
            ("1. 建物平面圖各樓層相對位置是否正確", self.f5_chk1),
            ("2. 建物位置是否正確", self.f5_chk2),
            ("3. 建物樓高是否正確", self.f5_chk3),
            ("4. 建物屬性是否正確(樓層、結構、門牌…)", self.f5_chk4),
            ("5. 是否確實完成三維化作業(檢附三維模型畫面)", self.f5_chk5),
        ]
        for label_text, var_obj in chk_list:
            r_item = tk.Frame(sec4, padx=8, pady=2)
            r_item.pack(fill=tk.X)
            cb = ttk.Checkbutton(r_item, text=label_text, variable=var_obj, command=self.refresh_preview)
            cb.pack(side=tk.LEFT)

        # 5. 備註與建號
        sec5 = ttk.LabelFrame(f, text="【備註與登畢建號填寫】")
        sec5.pack(fill=tk.X, pady=5)

        r_bld = tk.Frame(sec5, padx=8, pady=4)
        r_bld.pack(fill=tk.X)
        tk.Label(r_bld, text="建號 (登畢後填寫)：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_bld = ttk.Entry(r_bld, textvariable=self.f5_bld_no, width=12)
        e_bld.pack(side=tk.LEFT, padx=5)
        e_bld.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_bld, text="（例：1172，尚未登畢可留空）", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        r_note = tk.Frame(sec5, padx=8, pady=4)
        r_note.pack(fill=tk.X)
        tk.Label(r_note, text="其他備註說明：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_note = ttk.Entry(r_note, textvariable=self.f5_note, width=38)
        e_note.pack(side=tk.LEFT, padx=5)
        e_note.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_note, text="（固定附註：※如有特殊情形請詳列於備註欄。）", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        r_sign = tk.Frame(sec5, padx=8, pady=4)
        r_sign.pack(fill=tk.X)
        tk.Label(r_sign, text="💡 簽核欄（承辦員、檢查人員、課長）一律保留空白供實體蓋章，下方日期欄預設留白手填。", font=("微軟正黑體", 9), fg="#2980b9").pack(side=tk.LEFT)

    # =========================================================================
    # 建立表單六：囑託事項表（法院／鎮公所調解委員會／自訂機關）
    # =========================================================================
    def create_form_template_6(self):
        f = tk.Frame(self.scrollable_form, bg=self.P["surface"], padx=10, pady=10)
        self.form_frames[5] = f

        # 1. 囑託機關與文號（機關不寫死：法院／鎮公所調解委員會／自訂）
        sec1 = ttk.LabelFrame(f, text="【囑託機關與囑託文號】")
        sec1.pack(fill=tk.X, pady=5)

        r_agency = tk.Frame(sec1, padx=8, pady=4)
        r_agency.pack(fill=tk.X)
        tk.Label(r_agency, text="囑託機關：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        cb_agency = ttk.Combobox(r_agency, textvariable=self.f6_agency_type,
                                 values=["法院", "鎮公所調解委員會", "自訂機關"], state="readonly", width=18)
        cb_agency.pack(side=tk.LEFT, padx=5)
        def _on_agency_type_change(ev=None):
            t = self.f6_agency_type.get()
            name = self.f6_court_name.get().strip()
            if t == "鎮公所調解委員會" and ("法院" in name or not name):
                self.f6_court_name.set("草屯鎮公所調解委員會")
            elif t == "法院" and ("調解委員會" in name or not name):
                self.f6_court_name.set("臺灣南投地方法院")
            self.refresh_preview()
        cb_agency.bind("<<ComboboxSelected>>", _on_agency_type_change)
        tk.Label(r_agency, text="（選調解委員會或自訂時，下方機關名稱可直接改）", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        r_crt = tk.Frame(sec1, padx=8, pady=4)
        r_crt.pack(fill=tk.X)
        tk.Label(r_crt, text="機關名稱：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        self.f6_court_combo = ttk.Combobox(r_crt, textvariable=self.f6_court_name, values=self._courts, width=28)
        self.f6_court_combo.pack(side=tk.LEFT, padx=5)
        self.f6_court_combo.bind("<<ComboboxSelected>>", lambda ev: self.refresh_preview())
        self.f6_court_combo.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Button(r_crt, text="➕ 存入清單", font=("微軟正黑體", 8, "bold"), bg="#27ae60", fg="white", relief="flat", padx=6, pady=2,
                  command=self._save_current_court_name).pack(side=tk.LEFT, padx=2)
        tk.Button(r_crt, text="🏛️ 管理清單", font=("微軟正黑體", 8), bg="#34495e", fg="white", relief="flat", padx=6, pady=2,
                  command=self.show_court_manager).pack(side=tk.LEFT, padx=2)

        r_doc = tk.Frame(sec1, padx=8, pady=4)
        r_doc.pack(fill=tk.X)
        tk.Label(r_doc, text="囑託文號：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_doc = ttk.Entry(r_doc, textvariable=self.f6_doc_no, width=42)
        e_doc.pack(side=tk.LEFT, padx=5)
        e_doc.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_doc, text="（例：投簡揚民易 115 投檢調 40 字第 1159004585 號）", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        # 2. 坐落地號
        sec2 = ttk.LabelFrame(f, text="【坐落地號】")
        sec2.pack(fill=tk.X, pady=5)

        r_loc = tk.Frame(sec2, padx=8, pady=4)
        r_loc.pack(fill=tk.X)
        tk.Label(r_loc, text="縣市：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_cty = ttk.Entry(r_loc, textvariable=self.f6_county, width=8)
        e_cty.pack(side=tk.LEFT, padx=2)
        e_cty.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        tk.Label(r_loc, text="鄉鎮市區：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(6, 0))
        e_twn = ttk.Entry(r_loc, textvariable=self.f6_town, width=8)
        e_twn.pack(side=tk.LEFT, padx=2)
        e_twn.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        tk.Label(r_loc, text="地段：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(6, 0))
        e_sec = ttk.Entry(r_loc, textvariable=self.f6_section, width=12)
        e_sec.pack(side=tk.LEFT, padx=2)
        e_sec.bind("<KeyRelease>", lambda ev: self.refresh_preview())

        tk.Label(r_loc, text="小段：", font=("微軟正黑體", 10)).pack(side=tk.LEFT, padx=(6, 0))
        e_sub = ttk.Entry(r_loc, textvariable=self.f6_sub_section, width=8)
        e_sub.pack(side=tk.LEFT, padx=2)
        e_sub.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_loc, text="（無則留空）", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        r_lno = tk.Frame(sec2, padx=8, pady=4)
        r_lno.pack(fill=tk.X)
        tk.Label(r_lno, text="地　　號：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        e_lno = ttk.Entry(r_lno, textvariable=self.f6_land_no, width=12)
        e_lno.pack(side=tk.LEFT, padx=2)
        e_lno.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_lno, text="地號（例：266）", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        # 3. 現場履勘時間
        sec3 = ttk.LabelFrame(f, text="【現場履勘時間】")
        sec3.pack(fill=tk.X, pady=5)

        r_time = tk.Frame(sec3, padx=8, pady=4)
        r_time.pack(fill=tk.X)
        tk.Label(r_time, text="時間：", font=("微軟正黑體", 10)).pack(side=tk.LEFT)
        tk.Label(r_time, text="民國").pack(side=tk.LEFT, padx=(2, 0))
        e_y = ttk.Entry(r_time, textvariable=self.f6_year, width=5)
        e_y.pack(side=tk.LEFT, padx=2)
        e_y.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_time, text="年").pack(side=tk.LEFT)

        e_m = ttk.Entry(r_time, textvariable=self.f6_month, width=4)
        e_m.pack(side=tk.LEFT, padx=2)
        e_m.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_time, text="月").pack(side=tk.LEFT)

        e_d = ttk.Entry(r_time, textvariable=self.f6_day, width=4)
        e_d.pack(side=tk.LEFT, padx=2)
        e_d.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_time, text="日").pack(side=tk.LEFT)

        cb_ampm = ttk.Combobox(r_time, textvariable=self.f6_ampm, values=["上午", "下午"], state="readonly", width=5)
        cb_ampm.pack(side=tk.LEFT, padx=(8, 2))
        cb_ampm.bind("<<ComboboxSelected>>", lambda ev: self.refresh_preview())

        e_hr = ttk.Entry(r_time, textvariable=self.f6_hour, width=4)
        e_hr.pack(side=tk.LEFT, padx=2)
        e_hr.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_time, text="時").pack(side=tk.LEFT)

        e_mi = ttk.Entry(r_time, textvariable=self.f6_minute, width=4)
        e_mi.pack(side=tk.LEFT, padx=2)
        e_mi.bind("<KeyRelease>", lambda ev: self.refresh_preview())
        tk.Label(r_time, text="分").pack(side=tk.LEFT)

        tk.Button(r_time, text="📅 今天 10:00", font=("微軟正黑體", 8), bg="#3498db", fg="white", relief="flat",
                  command=lambda: [self.f6_year.set(get_today_roc()[0]), self.f6_month.set(get_today_roc()[1]), self.f6_day.set(get_today_roc()[2]), self.f6_ampm.set("上午"), self.f6_hour.set("10"), self.f6_minute.set("00"), self.refresh_preview()]).pack(side=tk.LEFT, padx=8)

        # 4. 法官囑託事項
        sec4 = ttk.LabelFrame(f, text="【囑託事項 (預設空白供現場手寫)】")
        sec4.pack(fill=tk.X, pady=5)

        r_inst_tip = tk.Frame(sec4, padx=8, pady=2)
        r_inst_tip.pack(fill=tk.X)
        tk.Label(r_inst_tip, text="💡 預設列印空白方框供現場書寫記錄；若有事先囑託內容，可填寫於下方：", font=("微軟正黑體", 9), fg="#7f8c8d").pack(side=tk.LEFT)

        r_inst_txt = tk.Frame(sec4, padx=8, pady=4)
        r_inst_txt.pack(fill=tk.X)
        self.txt_f6_inst = tk.Text(r_inst_txt, height=4, width=50, font=("微軟正黑體", 10))
        self.txt_f6_inst.pack(side=tk.LEFT, fill=tk.X, expand=True)
        if self.f6_instructions.get():
            self.txt_f6_inst.insert(tk.END, self.f6_instructions.get())
        self.txt_f6_inst.bind("<KeyRelease>", lambda ev: [self.f6_instructions.set(self.txt_f6_inst.get("1.0", tk.END).strip()), self.refresh_preview()])

        # 5. 版面說明
        sec5 = ttk.LabelFrame(f, text="【版面規格與簽章區】")
        sec5.pack(fill=tk.X, pady=5)
        r_info = tk.Frame(sec5, padx=8, pady=4)
        r_info.pack(fill=tk.X)
        tk.Label(r_info, text="💡 本表單以標準 A4 單頁滿頁規格產製，上半部保留大面積【說明略圖(點之記)】空白手繪區，\n　右下角已自動配置【囑託機關人員 簽章】與【鑑定人 簽章】專用簽章欄（選法院時為法院人員）。",
                 font=("微軟正黑體", 9), fg="#2980b9", justify=tk.LEFT).pack(side=tk.LEFT)

    def _update_tab_buttons_ui(self, active_idx):
        """更新頁籤按鈕高亮狀態與標題提示（選中主色，比照出納程式）"""
        if not hasattr(self, "tab_buttons"):
            return
        for i, btn in enumerate(self.tab_buttons):
            if i == active_idx:
                btn.configure(fg_color=self.accent[0], hover_color=self.accent[1],
                              text_color="#ffffff", font=self._font(12, bold=True))
            else:
                btn.configure(fg_color=("gray85", "gray30"),
                              hover_color=("gray75", "gray40"),
                              text_color=("gray15", "gray90"), font=self._font(12))
        if hasattr(self, "form_header_lbl") and hasattr(self, "tab_titles") and active_idx < len(self.tab_titles):
            title_text = self.tab_titles[active_idx][0]
            self.form_header_lbl.configure(text=f"📝 {title_text} - 欄位填寫區")

    def switch_to_tab(self, idx):
        """切換至指定頁籤"""
        self.save_state()
        if hasattr(self, "tpl_combo"):
            try:
                self.tpl_combo.current(idx)
            except Exception:
                pass
        self.show_form_frame(idx)
        self.refresh_preview()

    def clear_current_form(self):
        """清空目前表單資料"""
        from tkinter import messagebox
        idx = self.current_template_idx.get()
        form_name = self.tab_titles[idx][0] if hasattr(self, "tab_titles") and idx < len(self.tab_titles) else "目前表單"
        if not messagebox.askyesno("清空確認", f"確定要清空【{form_name}】目前填寫的欄位內容嗎？\n(基本格式與其他表單不受影響)"):
            return
        
        y, m, d = get_today_roc()
        if idx == 0:
            # 派車單
            self.f4_app_y.set(y)
            self.f4_app_m.set(m)
            self.f4_app_d.set(d)
            self.f4_user_dept.set("")
            self.f4_applicant.set("")
            self.f4_car_type.set("機車")
            self.f4_start_y.set(y)
            self.f4_start_m.set(m)
            self.f4_start_d.set(d)
            self.f4_start_h.set("")
            self.f4_start_min.set("")
            self.f4_end_y.set(y)
            self.f4_end_m.set(m)
            self.f4_end_d.set(d)
            self.f4_end_h.set("")
            self.f4_end_min.set("")
            self.f4_peers.set("")
            if hasattr(self, "f4_dest_vars"):
                for v in self.f4_dest_vars.values():
                    v.set(False)
            self.f4_dest_custom.set("")
            self.f4_purpose.set("")
        elif idx == 1:
            # 規費退還申請書
            self.f1_app_y.set("")
            self.f1_app_m.set("")
            self.f1_app_d.set("")
            self.f1_reason_type.set("")
            self.f1_reason_other_desc.set("")
            self.f1_case_type_soil.set(False)
            self.f1_case_rec_y.set("")
            self.f1_case_rec_m.set("")
            self.f1_case_rec_d.set("")
            self.f1_case_no_soil.set("")
            self.f1_case_type_build.set(False)
            self.f1_case_rec_y2.set("")
            self.f1_case_rec_m2.set("")
            self.f1_case_rec_d2.set("")
            self.f1_case_no_build.set("")
            self.f1_has_reject_date.set(False)
            self.f1_reject_y.set("")
            self.f1_reject_m.set("")
            self.f1_reject_d.set("")
            self.f1_has_survey_date.set(False)
            self.f1_survey_y.set("")
            self.f1_survey_m.set("")
            self.f1_survey_d.set("")
            self.f1_calc_paid.set("")
            self.f1_calc_deduct.set("")
            self.f1_total_refund.set("")
            self.f1_reg_fee.set("")
            self.f1_land_survey_fee.set("")
            self.f1_supply_fee.set("")
            self.f1_cert_fee.set("")
            self.f1_build_survey_fee.set("")
            self.f1_fine_fee.set("")
            self.f1_other_fee.set("")
            self.f1_pay_cash.set(False)
            self.f1_pay_check.set(False)
            self.f1_check_mail.set(False)
            self.f1_check_self.set(False)
            self.f1_doc_receipt.set(False)
            self.f1_receipt_count.set("")
            self.f1_doc_idcard.set(False)
            self.f1_idcard_count.set("")
            self.f1_doc_other.set(False)
            self.f1_app_name.set("")
            self.f1_app_id.set("")
            self.f1_app_addr.set("")
            self.f1_app_tel.set("")
            self.f1_agent_name.set("")
            self.f1_agent_id.set("")
            self.f1_agent_addr.set("")
            self.f1_agent_tel.set("")
            self.f1_delegate_agree.set("")
            self.f1_desc_text.set("")
        elif idx == 2:
            # 溢繳簽辦單
            self.f3_apply_y.set("")
            self.f3_apply_m.set("")
            self.f3_apply_d.set("")
            self.f3_case_no.set("")
            self.f3_payer.set("")
            self.f3_agent.set("")
            self.f3_sub_agent.set("")
            self.f3_rec_word.set("")
            self.f3_rec_no.set("")
            self.f3_calc_paid.set("")
            self.f3_calc_deduct.set("")
            self.f3_reg_fee.set("")
            self.f3_cert_fee.set("")
            self.f3_reg_fine_fee.set("")
            self.f3_land_survey_fee.set("")
            self.f3_build_survey_fee.set("")
            self.f3_fine_fee.set("")
            self.f3_other_fee.set("")
            self.f3_refund_fee.set("")
            self.f3_doc_type_reg.set(False)
            self.f3_doc_type_sur.set(False)
            self.f3_doc_type_bld.set(False)
        elif idx == 3:
            # 改期複丈簽呈
            self.f2_case_type.set("")
            self.f2_type_other_desc.set("")
            self.f2_rec_soil.set(False)
            self.f2_rec_build.set(False)
            self.f2_rec_y.set(y)
            self.f2_rec_m.set(m)
            self.f2_rec_d.set("")
            self.f2_rec_no.set("")
            self.f2_sur_y.set(y)
            self.f2_sur_m.set(m)
            self.f2_sur_d.set("")
            self.f2_r_other_desc.set("")
            self.f2_new_y.set("")
            self.f2_new_m.set("")
            self.f2_new_d.set("")
            self.f2_new_period.set("")
            self.f2_new_hour.set("")
            self.f2_sign_y.set(y)
            self.f2_sign_m.set(m)
            self.f2_sign_d.set(d)
        elif idx == 4:
            # 建物檢查表
            self.f5_apply_y.set(y)
            self.f5_apply_m.set(m)
            self.f5_apply_d.set(d)
            self.f5_rec_no.set("")
            self.f5_sec_name.set("")
            self.f5_build_no.set("")
            self.f5_applicant.set("")
            self.f5_note.set("")
        elif idx == 5:
            # 囑託事項表
            self.f6_rec_y.set(y)
            self.f6_rec_m.set(m)
            self.f6_rec_d.set(d)
            self.f6_rec_no.set("")
            self.f6_sec_name.set("")
            self.f6_land_no.set("")
            self.f6_doc_no.set("")
            self.f6_creditor.set("")
            self.f6_debtor.set("")
            self.f6_custom_items.set("")
            if hasattr(self, "f6_matters"):
                for v in self.f6_matters.values():
                    v.set(False)

        self.refresh_preview()
        if hasattr(self, "status_lbl"):
            self.status_lbl.configure(text=f"🧹 已清空【{form_name}】所有填寫欄位。")

    def show_form_frame(self, idx):
        """顯示指定範本表單（延遲建立尚未載入的頁籤）"""
        if 0 <= idx < len(self.form_frames) and self.form_frames[idx] is None:
            self._form_builders[idx]()
            if hasattr(self, "_apply_font_scale"):
                self._apply_font_scale()
        for i, frame in enumerate(self.form_frames):
            if frame is None:
                continue
            if i == idx:
                frame.pack(fill=tk.BOTH, expand=True)
            else:
                frame.pack_forget()
        self.current_template_idx.set(idx)
        if hasattr(self, "_update_tab_buttons_ui"):
            self._update_tab_buttons_ui(idx)

    def on_template_change(self, event=None):
        """切換範本"""
        self.save_state()
        if hasattr(self, "tpl_combo"):
            idx = self.tpl_combo.current()
        else:
            idx = self.current_template_idx.get()
        self.show_form_frame(idx)
        self.refresh_preview()

    def validate_and_check_dates(self, idx):
        """
        合理化檢查表單日期（如排除 14月52日等無效數字），
        並檢查收件日期是否小於填表日期（若等於或大於則跳出警告通知）。
        返回 (is_valid, should_proceed, error_or_warning_msg)
        """
        def check_date_tuple(y_str, m_str, d_str, label):
            y_str = (y_str or "").strip()
            m_str = (m_str or "").strip()
            d_str = (d_str or "").strip()
            if not y_str and not m_str and not d_str:
                return True, None, ""
            if not y_str or not m_str or not d_str:
                return False, None, f"【{label}】年月日填寫不完整，請完整填寫年月日！"
            try:
                y = int(y_str)
                m = int(m_str)
                d = int(d_str)
            except ValueError:
                return False, None, f"【{label}】民國年月日必須為數字！"
            if y <= 0 or y > 200:
                return False, None, f"【{label}】民國年份 ({y} 年) 不合理，請確認更正！"
            if not (1 <= m <= 12):
                return False, None, f"【{label}】月份 ({m} 月) 不合理！月份必須介於 1 至 12 月之間（不可為 {m} 月）。"
            ad_y = y + 1911
            try:
                dt = datetime.date(ad_y, m, d)
                return True, dt, ""
            except ValueError:
                return False, None, f"【{label}】日期 ({d} 日) 不合理！民國 {y} 年 {m} 月無此日期（不可為 {d} 日或 2 月 30 日）。"

        # 針對各表單檢查
        # 表單一：地政規費退還申請書 (idx == 1)
        if idx == 1:
            ok, dt_app, msg = check_date_tuple(self.f1_app_y.get(), self.f1_app_m.get(), self.f1_app_d.get(), "申請日期(填表日期)")
            if not ok: return False, False, msg

            is_build = self.f1_case_type_build.get()
            rec_y = self.f1_case_rec_y2.get() if is_build else self.f1_case_rec_y.get()
            rec_m = self.f1_case_rec_m2.get() if is_build else self.f1_case_rec_m.get()
            rec_d = self.f1_case_rec_d2.get() if is_build else self.f1_case_rec_d.get()
            ok, dt_rec, msg = check_date_tuple(rec_y, rec_m, rec_d, "收件日期")
            if not ok: return False, False, msg

            if self.f1_has_reject_date.get():
                ok, _, msg = check_date_tuple(self.f1_reject_y.get(), self.f1_reject_m.get(), self.f1_reject_d.get(), "駁回日期")
                if not ok: return False, False, msg
            if self.f1_has_survey_date.get():
                ok, _, msg = check_date_tuple(self.f1_survey_y.get(), self.f1_survey_m.get(), self.f1_survey_d.get(), "複丈日期")
                if not ok: return False, False, msg

            if dt_rec and dt_app and dt_rec >= dt_app:
                rec_str = f"民國 {rec_y.strip()}年{rec_m.strip()}月{rec_d.strip()}日"
                app_str = f"民國 {self.f1_app_y.get().strip()}年{self.f1_app_m.get().strip()}月{self.f1_app_d.get().strip()}日"
                warn = f"⚠️ 收件日期與填表日期檢核提醒：\n\n【收件日期】{rec_str}\n【填表日期】{app_str}\n\n理論上收件日期應早於（小於）填表日期！\n目前收件日期等於或晚於填表日期，請確認是否填寫或辨識有誤。"
                return True, "confirm_needed", warn

        # 表單二：改期複丈簽呈 (idx == 3)
        elif idx == 3:
            ok, dt_sign, msg = check_date_tuple(self.f2_sign_y.get(), self.f2_sign_m.get(), self.f2_sign_d.get(), "簽呈日期(填表日期)")
            if not ok: return False, False, msg

            ok, dt_rec, msg = check_date_tuple(self.f2_rec_y.get(), self.f2_rec_m.get(), self.f2_rec_d.get(), "收件日期")
            if not ok: return False, False, msg

            ok, dt_sur, msg = check_date_tuple(self.f2_sur_y.get(), self.f2_sur_m.get(), self.f2_sur_d.get(), "原定複丈日期")
            if not ok: return False, False, msg

            ok, dt_new, msg = check_date_tuple(self.f2_new_y.get(), self.f2_new_m.get(), self.f2_new_d.get(), "改期後複丈日期")
            if not ok: return False, False, msg

            if dt_rec and dt_sign and dt_rec >= dt_sign:
                rec_str = f"民國 {self.f2_rec_y.get().strip()}年{self.f2_rec_m.get().strip()}月{self.f2_rec_d.get().strip()}日"
                sign_str = f"民國 {self.f2_sign_y.get().strip()}年{self.f2_sign_m.get().strip()}月{self.f2_sign_d.get().strip()}日"
                warn = f"⚠️ 收件日期與簽呈日期檢核提醒：\n\n【收件日期】{rec_str}\n【簽呈日期】{sign_str}\n\n理論上收件日期應早於（小於）簽呈填表日期！\n目前收件日期等於或晚於簽呈日期，請確認是否填寫或辨識有誤。"
                return True, "confirm_needed", warn

        # 表單三：溢繳地政規費退還簽辦單 (idx == 2)
        elif idx == 2:
            ok, _, msg = check_date_tuple(self.f3_apply_y.get(), self.f3_apply_m.get(), self.f3_apply_d.get(), "申請日期(填表日期)")
            if not ok: return False, False, msg

        # 表單四：派車單 (idx == 0)
        elif idx == 0:
            ok, _, msg = check_date_tuple(self.f4_year.get(), self.f4_month.get(), self.f4_day.get(), "用車日期(填表日期)")
            if not ok: return False, False, msg

        # 表單五：建物檢查表 (idx == 4)
        elif idx == 4:
            ok, dt_chk, msg = check_date_tuple(self.f5_date_y.get(), self.f5_date_m.get(), self.f5_date_d.get(), "檢查日期")
            if not ok: return False, False, msg
            cy = self.f5_case_y.get().strip()
            dy = self.f5_date_y.get().strip()
            if cy and dy and cy.isdigit() and dy.isdigit() and int(cy) > int(dy):
                warn = f"⚠️ 收件年度 (民國 {cy} 年) 大於檢查年度 (民國 {dy} 年)，請確認是否合理！"
                return True, "confirm_needed", warn

        # 表單六：囑託事項表 (idx == 5)
        elif idx == 5:
            ok, _, msg = check_date_tuple(self.f6_year.get(), self.f6_month.get(), self.f6_day.get(), "勘測日期")
            if not ok: return False, False, msg

        return True, True, ""

    def apply_ocr_data(self, data):
        """將 OCR 辨識到的收件日期、字號自動帶入當前表單（不辨識收件時間與收件人員）"""
        if not data:
            return

        y = data.get("year", "").strip()
        m = data.get("month", "").strip()
        d = data.get("day", "").strip()
        cword = data.get("case_word", "草土").strip()
        cno = data.get("case_no", "").strip()

        idx = self.current_template_idx.get()

        # 表單一：地政規費退還申請書 (idx == 1)
        if idx == 1:
            if y: self.f1_app_y.set(y)
            if m: self.f1_app_m.set(m)
            if d: self.f1_app_d.set(d)
            if cword == "草建":
                self.f1_case_type_build.set(True)
                self.f1_case_type_soil.set(False)
                if y: self.f1_case_rec_y2.set(y)
                if m: self.f1_case_rec_m2.set(m)
                if d: self.f1_case_rec_d2.set(d)
                if cno: self.f1_case_no_build.set(cno)
            else:
                self.f1_case_type_soil.set(True)
                self.f1_case_type_build.set(False)
                if y: self.f1_case_rec_y.set(y)
                if m: self.f1_case_rec_m.set(m)
                if d: self.f1_case_rec_d.set(d)
                if cno: self.f1_case_no_soil.set(cno)
            self.generate_f1_desc()

        # 表單二：改期複丈簽呈 (idx == 3)
        elif idx == 3:
            if y:
                self.f2_rec_y.set(y)
                self.f2_sur_y.set(y)
                self.f2_sign_y.set(y)
            if m:
                self.f2_rec_m.set(m)
                self.f2_sur_m.set(m)
                self.f2_sign_m.set(m)
            if d:
                self.f2_rec_d.set(d)
                self.f2_sur_d.set(d)
                self.f2_sign_d.set(d)
            if cword == "草建":
                self.f2_rec_build.set(True)
                self.f2_rec_soil.set(False)
            else:
                self.f2_rec_soil.set(True)
                self.f2_rec_build.set(False)
            if cno: self.f2_rec_no.set(cno)

        # 表單三：溢繳地政規費退還簽辦單 (idx == 2)
        elif idx == 2:
            if y: self.f3_apply_y.set(y)
            if m: self.f3_apply_m.set(m)
            if d: self.f3_apply_d.set(d)
            if cword: self.f3_case_word.set(cword)
            if cno: self.f3_case_no.set(cno)

        # 表單四：派車單 (idx == 0)
        elif idx == 0:
            if y: self.f4_year.set(y)
            if m: self.f4_month.set(m)
            if d: self.f4_day.set(d)

        # 表單五：建物檢查表 (idx == 4)
        elif idx == 4:
            if y:
                self.f5_year.set(y)
                self.f5_date_y.set(y)
                self.f5_case_y.set(y)
            if m: self.f5_date_m.set(m)
            if d: self.f5_date_d.set(d)
            self.f5_case_word.set("草建")  # 建物檢查表固定為草建
            if cno: self.f5_case_no.set(cno)

        # 表單六：囑託事項表 (idx == 5)
        elif idx == 5:
            if y: self.f6_year.set(y)
            if m: self.f6_month.set(m)
            if d: self.f6_day.set(d)

        self.refresh_preview()
        msg_parts = []
        if y or m or d:
            msg_parts.append(f"民國 {y}年{m}月{d}日")
        if cno:
            msg_parts.append(f"{cword}字第{cno}號")
        self.status_lbl.config(text=f"✅ 已成功從戳章辨識自動帶入：{'，'.join(msg_parts)}")

        # 即時進行日期合理化與收件日期<填表日期檢核
        is_valid, should_proceed, chk_msg = self.validate_and_check_dates(idx)
        if not is_valid:
            messagebox.showwarning("日期不合理提醒", f"⚠️ 辨識帶入的日期不合理：\n\n{chk_msg}\n\n請檢查更正！")
        elif should_proceed == "confirm_needed":
            messagebox.showwarning("日期檢核提醒", chk_msg)

    def open_mobile_ocr_window(self):
        """開啟手機拍照辨識視窗 (4G 連線 + 本機離線 OCR)"""
        win = tk.Toplevel(self)
        win.title("📱 手機拍照辨識 (4G/離線OCR)")
        win.geometry("540x720")
        win.resizable(False, False)
        win.configure(bg="#f8fafc")
        win.attributes('-topmost', True)

        # 標題
        head_f = tk.Frame(win, bg="#8e44ad", pady=12)
        head_f.pack(fill=tk.X)
        tk.Label(head_f, text="📱 手機拍照自動填入 (4G行動網路 + 本機離線OCR)", font=("微軟正黑體", 13, "bold"), fg="white", bg="#8e44ad").pack()
        tk.Label(head_f, text="手機無須連線辦公室 Wi-Fi，使用自身 4G/5G 掃碼即可拍照！", font=("微軟正黑體", 9), fg="#e8daef", bg="#8e44ad").pack(pady=(2, 0))

        # 中間主內容
        content_f = tk.Frame(win, bg="#f8fafc", padx=20, pady=10)
        content_f.pack(fill=tk.BOTH, expand=True)

        status_lbl = tk.Label(content_f, text="📡 正在啟動本機伺服器並建立安全通道，請稍候...", font=("微軟正黑體", 10), fg="#2980b9", bg="#f8fafc")
        status_lbl.pack(pady=4)

        qr_label = tk.Label(content_f, bg="#f8fafc")
        qr_label.pack(pady=4)

        url_entry = ttk.Entry(content_f, width=45, font=("Consolas", 9), justify="center")
        url_entry.pack(pady=4)

        tip_lbl = tk.Label(content_f, text="💡 操作步驟：\n1. 用手機 (4G/5G) 掃描上方 QR Code。\n2. 點擊「開啟相機拍照」對準公文收件戳章。\n3. 照片上傳後直接由本機離線 OCR 辨識，立即自動填入！",
                           font=("微軟正黑體", 9), fg="#555", bg="#f8fafc", justify=tk.LEFT)
        tip_lbl.pack(pady=6, anchor="w")

        # 備用按鈕：電腦端選取照片測試
        def pick_local_file():
            path = filedialog.askopenfilename(
                title="選取公文戳章照片進行離線辨識",
                filetypes=[("圖片檔案", "*.jpg;*.jpeg;*.png;*.bmp")]
            )
            if not path:
                return
            status_lbl.config(text="⏳ 電腦正在離線辨識選取的照片...", fg="#e67e22")
            win.update()
            try:
                import mobile_ocr_service
                with open(path, "rb") as f:
                    res = mobile_ocr_service.parse_stamp_data(f.read())
                if res.get("status") == "ok":
                    on_received(res["data"])
                else:
                    messagebox.showwarning("辨識失敗", res.get("message", "未能偵測到文字"), parent=win)
                    status_lbl.config(text="❌ 辨識失敗，請重新選取", fg="#c0392b")
            except Exception as e:
                messagebox.showerror("錯誤", f"讀取或辨識失敗：{e}", parent=win)

        tk.Button(content_f, text="📂 或從電腦選取照片直接辨識測試", font=("微軟正黑體", 9), bg="#ecf0f1", fg="#2c3e50", relief="groove",
                  padx=10, pady=4, command=pick_local_file).pack(pady=4)

        # 辨識結果顯示區
        res_frame = tk.LabelFrame(content_f, text="【辨識結果】", font=("微軟正黑體", 9, "bold"), bg="#ffffff", padx=10, pady=6)
        res_frame.pack(fill=tk.X, pady=6)

        res_text_var = tk.StringVar(value="尚未接收到照片...")
        tk.Label(res_frame, textvariable=res_text_var, font=("微軟正黑體", 10), fg="#27ae60", bg="#ffffff", justify=tk.LEFT).pack(anchor="w")

        # 月份與號數切換按鈕區
        month_options_container = tk.Frame(res_frame, bg="#ffffff")
        month_options_container.pack(fill=tk.X, pady=(4, 0))

        options_container = tk.Frame(res_frame, bg="#ffffff")
        options_container.pack(fill=tk.X, pady=(2, 0))

        server_ref = [None]
        latest_data_ref = [{}]

        def update_display_message():
            y = latest_data_ref[0].get("year", "--")
            m = latest_data_ref[0].get("month", "--")
            d = latest_data_ref[0].get("day", "--")
            cword = latest_data_ref[0].get("case_word", "草土")
            cno = latest_data_ref[0].get("case_no", "")
            msg = f"🎉 辨識成功！已自動填入當前表單：\n• 收件日期：民國 {y} 年 {m} 月 {d} 日\n• 收件字號：{cword} 字第 {cno} 號"
            res_text_var.set(msg)

        def update_month_selection(new_m):
            if server_ref[0] and server_ref[0].latest_data:
                server_ref[0].latest_data["month"] = new_m
            latest_data_ref[0]["month"] = new_m
            self.apply_ocr_data({"month": new_m})
            update_display_message()

        def update_case_no_selection(new_cno):
            if server_ref[0] and server_ref[0].latest_data:
                server_ref[0].latest_data["case_no"] = new_cno
            latest_data_ref[0]["case_no"] = new_cno
            self.apply_ocr_data({"case_no": new_cno})
            update_display_message()

        def on_received(data):
            latest_data_ref[0] = data
            self.apply_ocr_data(data)
            try:
                self.bell()
            except Exception:
                pass
            update_display_message()
            status_lbl.config(text="✅ 手機上傳辨識成功！已自動帶入左側欄位！", fg="#27ae60")

            # 重新產生月份切換按鈕
            for w in month_options_container.winfo_children():
                w.destroy()
            m_opts = data.get("month_options", [])
            if len(m_opts) > 1:
                tk.Label(month_options_container, text="📌 切換月份：", font=("微軟正黑體", 9, "bold"), fg="#555", bg="#ffffff").pack(side=tk.LEFT, padx=(0, 4))
                for opt in m_opts:
                    btn = tk.Button(month_options_container, text=f"【{opt}月】", font=("微軟正黑體", 9),
                                    bg="#fef9e7", fg="#d35400", relief="groove", padx=6, pady=2,
                                    command=lambda val=opt: update_month_selection(val))
                    btn.pack(side=tk.LEFT, padx=3)

            # 重新產生號數快速切換按鈕
            for w in options_container.winfo_children():
                w.destroy()
            opts = data.get("case_options", [])
            if len(opts) > 1:
                tk.Label(options_container, text="📌 快速切換號數：", font=("微軟正黑體", 9, "bold"), fg="#555", bg="#ffffff").pack(side=tk.LEFT, padx=(0, 4))
                for opt in opts:
                    btn = tk.Button(options_container, text=f"【{opt}】", font=("微軟正黑體", 9),
                                    bg="#e8f4f8", fg="#2980b9", relief="groove", padx=6, pady=2,
                                    command=lambda val=opt: update_case_no_selection(val))
                    btn.pack(side=tk.LEFT, padx=3)

        def start_server_and_tunnel():
            try:
                import mobile_ocr_service
                import qrcode
                from PIL import ImageTk
                srv = mobile_ocr_service.MobileOCRServer(port=5000, on_data_received=lambda d: win.after(0, lambda: on_received(d)))
                server_ref[0] = srv
                srv.start_server_in_thread()
                url = srv.start_tunnel()

                def update_ui():
                    if url and win.winfo_exists():
                        status_lbl.config(text="🟢 連線就緒！請用手機 (4G) 掃描 QR Code 拍照：", fg="#27ae60")
                        url_entry.delete(0, tk.END)
                        url_entry.insert(0, url)

                        # 產製 QR Code
                        qr = qrcode.QRCode(box_size=5, border=2)
                        qr.add_data(url)
                        qr.make(fit=True)
                        qr_img = qr.make_image(fill_color="#2c3e50", back_color="white")
                        photo = ImageTk.PhotoImage(qr_img)
                        qr_label.config(image=photo)
                        qr_label.image = photo
                    elif win.winfo_exists():
                        status_lbl.config(text="❌ 無法取得連線網址，請確認網路連線", fg="#c0392b")

                win.after(0, update_ui)
            except Exception as ex:
                def show_err():
                    if win.winfo_exists():
                        status_lbl.config(text=f"❌ 啟動失敗：{ex}", fg="#c0392b")
                win.after(0, show_err)

        threading.Thread(target=start_server_and_tunnel, daemon=True).start()

        def on_close():
            if server_ref[0]:
                server_ref[0].stop()
            win.destroy()

        win.protocol("WM_DELETE_WINDOW", on_close)

    def apply_today_date(self):
        """重設為今天日期"""
        y, m, d = get_today_roc()
        self.f4_year.set(y); self.f4_month.set(m); self.f4_day.set(d)
        self.f1_app_y.set(y); self.f1_app_m.set(m); self.f1_app_d.set(d)
        self.f2_sign_y.set(y); self.f2_sign_m.set(m); self.f2_sign_d.set(d)
        self.f3_apply_y.set(y); self.f3_apply_m.set(m); self.f3_apply_d.set(d)
        self.f3_notify_date.set(f"{y}.{m}.{d}")
        self.f5_year.set(y); self.f5_date_y.set(y); self.f5_date_m.set(m); self.f5_date_d.set(d)
        self.f5_case_y.set(y)
        self.f6_year.set(y); self.f6_month.set(m); self.f6_day.set(d)
        self.refresh_preview()
        messagebox.showinfo("提示", f"已成功更新為今天日期：民國 {y} 年 {m} 月 {d} 日")

    def load_sample_data(self, idx):
        """載入範例資料"""
        y, m, d = get_today_roc()
        if idx == 0:
            self.f4_title.set("南投縣草屯地政事務所")
            self.f4_year.set(y)
            self.f4_month.set(m)
            self.f4_day.set(d)
            self.f4_section.set("第三課")
            self.f4_job_title.set("測量員")
            self.f4_applicant.set("陳玠穎")
            self.f4_driver.set("陳玠穎")
            self.f4_license_no.set("")
            self.f4_passengers.set("梁崇智, 周朝琴")
            self.f4_depart_time.set("08:00")
            self.f4_return_time.set("17:00")
            self.f4_location.set("埔里地政事務所宿舍原址")
            self.f4_purpose.set("參加埔里地政事務所宿舍改建暨托嬰中心新建工程動土典禮及地政業務洽辦")
            self.f4_depart_route.set("草屯>埔里")
            self.f4_return_route.set("埔里>草屯")
            self.f4_start_mileage.set("")
            self.f4_end_mileage.set("")
            self.f4_mileage.set("")
            self.f4_fuel_liter.set("")
            self.f4_note.set("")
        elif idx == 1:
            self.f1_app_name.set("王大明")
            self.f1_app_id.set("L123456789")
            self.f1_app_addr.set("南投縣草屯鎮中正路100號")
            self.f1_app_tel.set("0912-345678")
            self.f1_case_type_soil.set(True)
            self.f1_case_rec_y.set(y)
            self.f1_case_rec_m.set(m)
            self.f1_case_rec_d.set(d)
            self.f1_case_no_soil.set("12345")
            self.f1_reason_type.set("reject")
            self.f1_calc_paid.set("4000")
            self.f1_calc_deduct.set("800")
            self.f1_pay_cash.set(True)
            self.f1_doc_receipt.set(True)
            self.f1_receipt_count.set("1")
            self.f1_doc_idcard.set(True)
            self.f1_idcard_count.set("1")
            self.f1_agent_name.set("張代理")
            self.f1_agent_id.set("L987654321")
            self.f1_agent_addr.set("南投縣草屯鎮成功路200號")
            self.f1_agent_tel.set("0922-333444")
            self.f1_delegate_agree.set("agree")
            self.calculate_f1_refund()
        elif idx == 2:
            self.f3_agency.set("南投縣草屯地政事務所")
            self.f3_apply_y.set(y)
            self.f3_apply_m.set(m)
            self.f3_apply_d.set(d)
            self.f3_case_word.set("草土")
            self.f3_case_no.set("12345")
            self.f3_payer.set("王大明")
            self.f3_agent.set("張代理")
            self.f3_sub_agent.set("")
            self.f3_rec_word.set("草收")
            self.f3_rec_no.set("001234")
            self.f3_calc_paid.set("1800")
            self.f3_calc_deduct.set("800")
            self.f3_doc_type_sur.set(True)
            self.f3_doc_type_reg.set(False)
            self.f3_doc_type_bld.set(False)
            self.f3_doc_type_oth.set(False)
            self.f3_copy_count.set("1")
            self.f3_pay_cash.set(True)
            self.f3_pay_check.set(False)
            self.f3_check_mail.set(False)
            self.f3_check_self.set(False)
            self.f3_delegate_agree.set("agree")
            self.f3_receiver.set("王大明")
            self.f3_notify_by_phone.set(True)
            self.f3_notify_person.set("")
            self.f3_notify_date.set("")
            self.calculate_f3_refund()
        elif idx == 3:
            self.f2_case_type.set("land")
            self.f2_rec_soil.set(True)
            self.f2_rec_build.set(False)
            self.f2_rec_label_text.set("日  收件草土字第")
            self.f2_rec_no.set("9876")
            self.f2_sur_d.set(d)
            self.f2_reason.set("rain")
            self.f2_new_y.set("")
            self.f2_new_m.set("")
            self.f2_new_d.set("")
            self.f2_new_period.set("")
            self.f2_new_hour.set("")
        elif idx == 4:
            self.f5_agency.set("南投縣草屯地政事務所")
            self.f5_year.set(y)
            self.f5_date_y.set(y)
            self.f5_date_m.set("10")
            self.f5_date_d.set("8")
            self.f5_case_y.set(y)
            self.f5_case_word.set("草建")
            self.f5_case_no.set("32500")
            self.f5_section.set("新興段")
            self.f5_building_count.set("1")
            self.f5_number_count.set("1")
            self.f5_has_vector.set("")
            self.f5_draw_date.set("")
            self.f5_chk1.set(True)
            self.f5_chk2.set(True)
            self.f5_chk3.set(True)
            self.f5_chk4.set(True)
            self.f5_chk5.set(True)
            self.f5_bld_no.set("1172")
            self.f5_note.set("")
        elif idx == 5:
            self.f6_agency_type.set("法院")
            self.f6_court_name.set("臺灣南投地方法院")
            self.f6_doc_no.set("投簡揚民易 115 投檢調 40 字\n第 1159004585 號")
            self.f6_county.set("南投縣")
            self.f6_town.set("草屯鎮")
            self.f6_section.set("碧峰段")
            self.f6_sub_section.set("")
            self.f6_land_no.set("266")
            self.f6_year.set(y)
            self.f6_month.set("08")
            self.f6_day.set("17")
            self.f6_ampm.set("上午")
            self.f6_hour.set("10")
            self.f6_minute.set("00")
            self.f6_instructions.set("")
            if hasattr(self, 'txt_f6_inst'):
                self.txt_f6_inst.delete("1.0", tk.END)
        self.refresh_preview()

    # =========================================================================
    # 收集資料
    # =========================================================================
    def get_data_f4(self):
        """收集派車單資料"""
        passengers = [p.strip() for p in self.f4_passengers.get().split(',') if p.strip()]
        return {
            'title': self.f4_title.get().strip() or "南投縣草屯地政事務所",
            'year': self.f4_year.get().strip(),
            'month': self.f4_month.get().strip(),
            'day': self.f4_day.get().strip(),
            'section': self.f4_section.get().strip() or "第二課",
            'job_title': self.f4_job_title.get().strip() or "測量員",
            'applicant': self.f4_applicant.get().strip(),
            'driver': self.f4_driver.get().strip(),
            'license_no': self.f4_license_no.get().strip(),
            'passengers': passengers,
            'depart_time': self.f4_depart_time.get().strip(),
            'return_time': self.f4_return_time.get().strip(),
            'location': self.f4_location.get().strip(),
            'purpose': self.f4_purpose.get().strip(),
            'depart_route': self.f4_depart_route.get().strip(),
            'return_route': self.f4_return_route.get().strip(),
            'start_mileage': self.f4_start_mileage.get().strip(),
            'end_mileage': self.f4_end_mileage.get().strip(),
            'mileage': self.f4_mileage.get().strip(),
            'fuel_liter': self.f4_fuel_liter.get().strip(),
            'note': self.f4_note.get().strip(),
        }

    def get_data_f1(self):
        rtype = self.f1_reason_type.get()
        return {
            'target_agency': self.f1_agency.get().strip(),
            'apply_year': self.f1_app_y.get().strip(),
            'apply_month': self.f1_app_m.get().strip(),
            'apply_day': self.f1_app_d.get().strip(),
            'reason_reject': (rtype == 'reject'),
            'reason_withdraw': (rtype == 'withdraw'),
            'reason_other': (rtype == 'other'),
            'reason_other_desc': self.f1_reason_other_desc.get().strip(),
            'case_type_soil': self.f1_case_type_soil.get(),
            'case_rec_y': self.f1_case_rec_y.get().strip(),
            'case_rec_m': self.f1_case_rec_m.get().strip(),
            'case_rec_d': self.f1_case_rec_d.get().strip(),
            'case_no_soil': self.f1_case_no_soil.get().strip(),
            'case_type_build': self.f1_case_type_build.get(),
            'case_rec_y2': self.f1_case_rec_y2.get().strip(),
            'case_rec_m2': self.f1_case_rec_m2.get().strip(),
            'case_rec_d2': self.f1_case_rec_d2.get().strip(),
            'case_no_build': self.f1_case_no_build.get().strip(),
            'has_reject_date': self.f1_has_reject_date.get(),
            'reject_y': self.f1_reject_y.get().strip(),
            'reject_m': self.f1_reject_m.get().strip(),
            'reject_d': self.f1_reject_d.get().strip(),
            'has_survey_date': self.f1_has_survey_date.get(),
            'survey_y': self.f1_survey_y.get().strip(),
            'survey_m': self.f1_survey_m.get().strip(),
            'survey_d': self.f1_survey_d.get().strip(),
            'reg_fee': self.f1_reg_fee.get().strip(),
            'land_survey_fee': self.f1_land_survey_fee.get().strip(),
            'supply_fee': self.f1_supply_fee.get().strip(),
            'cert_fee': self.f1_cert_fee.get().strip(),
            'build_survey_fee': self.f1_build_survey_fee.get().strip(),
            'fine_fee': self.f1_fine_fee.get().strip(),
            'other_fee': self.f1_other_fee.get().strip(),
            'total_refund': self.f1_total_refund.get().strip(),
            'pay_cash': self.f1_pay_cash.get(),
            'pay_check': self.f1_pay_check.get(),
            'check_mail': self.f1_check_mail.get(),
            'check_self': self.f1_check_self.get(),
            'doc_receipt': self.f1_doc_receipt.get(),
            'receipt_count': self.f1_receipt_count.get().strip(),
            'doc_idcard': self.f1_doc_idcard.get(),
            'idcard_count': self.f1_idcard_count.get().strip(),
            'doc_other': self.f1_doc_other.get(),
            'app_name': self.f1_app_name.get().strip(),
            'app_id': self.f1_app_id.get().strip(),
            'app_addr': self.f1_app_addr.get().strip(),
            'app_tel': self.f1_app_tel.get().strip(),
            'agent_name': self.f1_agent_name.get().strip(),
            'agent_id': self.f1_agent_id.get().strip(),
            'agent_addr': self.f1_agent_addr.get().strip(),
            'agent_tel': self.f1_agent_tel.get().strip(),
            'delegate_agree': self.f1_delegate_agree.get(),
            'desc_text': self.f1_desc_text.get().strip(),
        }

    def get_data_f2(self):
        case_type = self.f2_case_type.get()
        reason = self.f2_reason.get()
        rec_word = ""
        if self.f2_rec_soil.get():
            rec_word = "草土"
        elif self.f2_rec_build.get():
            rec_word = "草建"

        return {
            'type_land': (case_type == 'land'),
            'type_build': (case_type == 'build'),
            'type_court': (case_type == 'court'),
            'type_other': (case_type == 'other'),
            'type_other_desc': self.f2_type_other_desc.get().strip() if case_type == 'other' else "",
            'rec_soil': self.f2_rec_soil.get(),
            'rec_build': self.f2_rec_build.get(),
            'rec_word': rec_word,
            'rec_y': self.f2_rec_y.get().strip(),
            'rec_m': self.f2_rec_m.get().strip(),
            'rec_d': self.f2_rec_d.get().strip(),
            'rec_no': self.f2_rec_no.get().strip(),
            'sur_y': self.f2_sur_y.get().strip(),
            'sur_m': self.f2_sur_m.get().strip(),
            'sur_d': self.f2_sur_d.get().strip(),
            'r_rain': (reason == 'rain'),
            'r_complex': (reason == 'complex'),
            'r_vast': (reason == 'vast'),
            'r_obstacle': (reason == 'obstacle'),
            'r_toolong': (reason == 'toolong'),
            'r_other': (reason == 'other'),
            'r_other_desc': self.f2_r_other_desc.get().strip() if reason == 'other' else "",
            'new_y': self.f2_new_y.get().strip(),
            'new_m': self.f2_new_m.get().strip(),
            'new_d': self.f2_new_d.get().strip(),
            'new_period': self.f2_new_period.get().strip(),
            'new_hour': self.f2_new_hour.get().strip(),
            'surveyor': "",
            'sign_y': self.f2_sign_y.get().strip(),
            'sign_m': self.f2_sign_m.get().strip(),
            'sign_d': self.f2_sign_d.get().strip(),
        }

    def get_data_f3(self):
        return {
            'target_agency': self.f3_agency.get().strip() or "南投縣草屯地政事務所",
            'apply_y': self.f3_apply_y.get().strip(),
            'apply_m': self.f3_apply_m.get().strip(),
            'apply_d': self.f3_apply_d.get().strip(),
            'case_word': self.f3_case_word.get().strip(),
            'case_no': self.f3_case_no.get().strip(),
            'payer': self.f3_payer.get().strip(),
            'agent': self.f3_agent.get().strip(),
            'sub_agent': self.f3_sub_agent.get().strip(),
            'rec_word': self.f3_rec_word.get().strip(),
            'rec_no': self.f3_rec_no.get().strip(),
            'reg_fee': self.f3_reg_fee.get().strip(),
            'cert_fee': self.f3_cert_fee.get().strip(),
            'reg_fine_fee': self.f3_reg_fine_fee.get().strip(),
            'land_survey_fee': self.f3_land_survey_fee.get().strip(),
            'build_survey_fee': self.f3_build_survey_fee.get().strip(),
            'fine_fee': self.f3_fine_fee.get().strip(),
            'other_fee': self.f3_other_fee.get().strip(),
            'refund_fee': self.f3_refund_fee.get().strip(),
            'doc_type_reg': self.f3_doc_type_reg.get(),
            'doc_type_sur': self.f3_doc_type_sur.get(),
            'doc_type_bld': self.f3_doc_type_bld.get(),
            'doc_type_oth': self.f3_doc_type_oth.get(),
            'copy_count': self.f3_copy_count.get().strip(),
            'pay_cash': self.f3_pay_cash.get(),
            'pay_check': self.f3_pay_check.get(),
            'check_mail': self.f3_check_mail.get(),
            'check_self': self.f3_check_self.get(),
            'delegate_agree': self.f3_delegate_agree.get(),
            'receiver': self.f3_receiver.get().strip(),
            'note': self.f3_note.get().strip(),
            'notify_by_phone': self.f3_notify_by_phone.get(),
            'notify_by_doc': self.f3_notify_by_doc.get(),
            'notify_person': self.f3_notify_person.get().strip(),
            'notify_date': self.f3_notify_date.get().strip(),
        }

    def get_data_f5(self):
        """收集建物檢查表資料"""
        return {
            'title_agency': self.f5_agency.get().strip() or "南投縣草屯地政事務所",
            'year': self.f5_year.get().strip() or "115",
            'date_y': self.f5_date_y.get().strip(),
            'date_m': self.f5_date_m.get().strip(),
            'date_d': self.f5_date_d.get().strip(),
            'case_y': self.f5_case_y.get().strip(),
            'case_word': self.f5_case_word.get().strip() or "草建",
            'case_no': self.f5_case_no.get().strip(),
            'section': self.f5_section.get().strip(),
            'building_count': self.f5_building_count.get().strip() or "1",
            'number_count': self.f5_number_count.get().strip() or "1",
            'has_vector': self.f5_has_vector.get().strip(),
            'draw_date': self.f5_draw_date.get().strip(),
            'chk1': self.f5_chk1.get(),
            'chk2': self.f5_chk2.get(),
            'chk3': self.f5_chk3.get(),
            'chk4': self.f5_chk4.get(),
            'chk5': self.f5_chk5.get(),
            'bld_no': self.f5_bld_no.get().strip(),
            'note': self.f5_note.get().strip(),
        }

    def get_data_f6(self):
        """收集囑託事項表資料"""
        return {
            'agency_type': self.f6_agency_type.get().strip() or "法院",
            'agency_name': self.f6_court_name.get().strip() or "臺灣南投地方法院",
            'court_name': self.f6_court_name.get().strip() or "臺灣南投地方法院",
            'doc_no': self.f6_doc_no.get().strip(),
            'county': self.f6_county.get().strip() or "南投縣",
            'town': self.f6_town.get().strip() or "草屯鎮",
            'section': self.f6_section.get().strip(),
            'sub_section': self.f6_sub_section.get().strip(),
            'land_no': self.f6_land_no.get().strip(),
            'year': self.f6_year.get().strip(),
            'month': self.f6_month.get().strip(),
            'day': self.f6_day.get().strip(),
            'ampm': self.f6_ampm.get().strip() or "上午",
            'hour': self.f6_hour.get().strip(),
            'minute': self.f6_minute.get().strip(),
            'instructions': self.f6_instructions.get().strip(),
        }

    # =========================================================================
    # 狀態保存與記憶 (記憶前一次輸入資訊)
    # =========================================================================
    def schedule_auto_save(self):
        """防手震自動存檔（1秒內若無新輸入則存檔）"""
        if hasattr(self, "_save_timer") and self._save_timer:
            self.after_cancel(self._save_timer)
        self._save_timer = self.after(1000, self.save_state)

    def _start_background_update_check(self):
        """開啟程式後背景靜默檢查是否有新版本，有更新時於右上角顯示通知圖示"""
        def on_found(ver_label):
            def _notify():
                try:
                    if not self.winfo_exists():
                        return
                    if getattr(self, "btn_update", None) is not None:
                        self.btn_update.configure(
                            text="🔔 有新版本",
                            fg_color="#ef4444",
                            text_color="white",
                            hover_color="#dc2626",
                        )
                    if hasattr(self, "status_lbl"):
                        self.status_lbl.configure(
                            text=f"🔔 發現新版本（{ver_label}），請點擊右上角「🔔 有新版本」立即更新！"
                        )
                except Exception:
                    pass
            try:
                self.after(0, _notify)
            except Exception:
                pass

        updater.check_has_update_silent(BASE_DIR, on_found)

    def check_for_updates(self):
        """程式內檢查更新（點擊立即顯示進度回饋，更新後自動重啟）"""
        accent, _ = self.accent

        def on_progress(btn_text, status_text):
            if getattr(self, "btn_update", None) is not None:
                self.btn_update.configure(text=btn_text, state="disabled")
            if hasattr(self, "status_lbl"):
                self.status_lbl.configure(text=status_text)

        def on_done(status):
            if getattr(self, "btn_update", None) is not None:
                self.btn_update.configure(
                    text="🔄 檢查更新",
                    state="normal",
                    fg_color="white",
                    text_color=accent,
                    hover_color="#e2e8f0",
                )
            if hasattr(self, "status_lbl"):
                if status == "latest":
                    self.status_lbl.configure(text="✨ 目前已經是最新版本。")
                else:
                    self.status_lbl.configure(text="✨ 系統就緒。請確認左側欄位後，點擊「產製 Word 報表」。")

        updater.check_for_updates(
            self,
            BASE_DIR,
            on_restart=self.save_state,
            on_progress=on_progress,
            on_done=on_done,
        )

    def on_closing(self):
        """關閉視窗前立即儲存狀態"""
        self.save_state()
        self.destroy()

    def collect_all_states(self):
        """收集所有表單的當前輸入資訊"""
        return {
            "last_template_idx": self.current_template_idx.get(),
            "form4": {
                "title": self.f4_title.get(),
                "year": self.f4_year.get(),
                "month": self.f4_month.get(),
                "day": self.f4_day.get(),
                "section": self.f4_section.get(),
                "job_title": self.f4_job_title.get(),
                "applicant": self.f4_applicant.get(),
                "driver": self.f4_driver.get(),
                "license_no": self.f4_license_no.get(),
                "passengers": self.f4_passengers.get(),
                "depart_time": self.f4_depart_time.get(),
                "return_time": self.f4_return_time.get(),
                "location": self.f4_location.get(),
                "purpose": self.f4_purpose.get(),
                "recent_purposes": self.f4_recent_purposes,
                "depart_route": self.f4_depart_route.get(),
                "return_route": self.f4_return_route.get(),
                "start_mileage": self.f4_start_mileage.get(),
                "end_mileage": self.f4_end_mileage.get(),
                "mileage": self.f4_mileage.get(),
                "fuel_liter": self.f4_fuel_liter.get(),
                "note": self.f4_note.get(),
            },
            "form1": {
                "agency": self.f1_agency.get(),
                "app_y": self.f1_app_y.get(),
                "app_m": self.f1_app_m.get(),
                "app_d": self.f1_app_d.get(),
                "reason_type": self.f1_reason_type.get(),
                "reason_other_desc": self.f1_reason_other_desc.get(),
                "case_type_soil": self.f1_case_type_soil.get(),
                "case_rec_y": self.f1_case_rec_y.get(),
                "case_rec_m": self.f1_case_rec_m.get(),
                "case_rec_d": self.f1_case_rec_d.get(),
                "case_no_soil": self.f1_case_no_soil.get(),
                "case_type_build": self.f1_case_type_build.get(),
                "case_rec_y2": self.f1_case_rec_y2.get(),
                "case_rec_m2": self.f1_case_rec_m2.get(),
                "case_rec_d2": self.f1_case_rec_d2.get(),
                "case_no_build": self.f1_case_no_build.get(),
                "has_reject_date": self.f1_has_reject_date.get(),
                "reject_y": self.f1_reject_y.get(),
                "reject_m": self.f1_reject_m.get(),
                "reject_d": self.f1_reject_d.get(),
                "has_survey_date": self.f1_has_survey_date.get(),
                "survey_y": self.f1_survey_y.get(),
                "survey_m": self.f1_survey_m.get(),
                "survey_d": self.f1_survey_d.get(),
                "calc_paid": self.f1_calc_paid.get(),
                "calc_deduct": self.f1_calc_deduct.get(),
                "total_refund": self.f1_total_refund.get(),
                "reg_fee": self.f1_reg_fee.get(),
                "land_survey_fee": self.f1_land_survey_fee.get(),
                "supply_fee": self.f1_supply_fee.get(),
                "cert_fee": self.f1_cert_fee.get(),
                "build_survey_fee": self.f1_build_survey_fee.get(),
                "fine_fee": self.f1_fine_fee.get(),
                "other_fee": self.f1_other_fee.get(),
                "pay_cash": self.f1_pay_cash.get(),
                "pay_check": self.f1_pay_check.get(),
                "check_mail": self.f1_check_mail.get(),
                "check_self": self.f1_check_self.get(),
                "doc_receipt": self.f1_doc_receipt.get(),
                "receipt_count": self.f1_receipt_count.get(),
                "doc_idcard": self.f1_doc_idcard.get(),
                "idcard_count": self.f1_idcard_count.get(),
                "doc_other": self.f1_doc_other.get(),
                "app_name": self.f1_app_name.get(),
                "app_id": self.f1_app_id.get(),
                "app_addr": self.f1_app_addr.get(),
                "app_tel": self.f1_app_tel.get(),
                "agent_name": self.f1_agent_name.get(),
                "agent_id": self.f1_agent_id.get(),
                "agent_addr": self.f1_agent_addr.get(),
                "agent_tel": self.f1_agent_tel.get(),
                "delegate_agree": self.f1_delegate_agree.get(),
                "desc_text": self.f1_desc_text.get(),
            },
            "form2": {
                "case_type": self.f2_case_type.get(),
                "type_other_desc": self.f2_type_other_desc.get(),
                "rec_soil": self.f2_rec_soil.get(),
                "rec_build": self.f2_rec_build.get(),
                "rec_y": self.f2_rec_y.get(),
                "rec_m": self.f2_rec_m.get(),
                "rec_d": self.f2_rec_d.get(),
                "rec_no": self.f2_rec_no.get(),
                "sur_y": self.f2_sur_y.get(),
                "sur_m": self.f2_sur_m.get(),
                "sur_d": self.f2_sur_d.get(),
                "reason": self.f2_reason.get(),
                "r_other_desc": self.f2_r_other_desc.get(),
                "new_y": self.f2_new_y.get(),
                "new_m": self.f2_new_m.get(),
                "new_d": self.f2_new_d.get(),
                "new_period": self.f2_new_period.get(),
                "new_hour": self.f2_new_hour.get(),
                "sign_y": self.f2_sign_y.get(),
                "sign_m": self.f2_sign_m.get(),
                "sign_d": self.f2_sign_d.get(),
            },
            "form3": {
                "agency": self.f3_agency.get(),
                "apply_y": self.f3_apply_y.get(),
                "apply_m": self.f3_apply_m.get(),
                "apply_d": self.f3_apply_d.get(),
                "case_word": self.f3_case_word.get(),
                "case_no": self.f3_case_no.get(),
                "payer": self.f3_payer.get(),
                "agent": self.f3_agent.get(),
                "sub_agent": self.f3_sub_agent.get(),
                "rec_word": self.f3_rec_word.get(),
                "rec_no": self.f3_rec_no.get(),
                "calc_paid": self.f3_calc_paid.get(),
                "calc_deduct": self.f3_calc_deduct.get(),
                "reg_fee": self.f3_reg_fee.get(),
                "cert_fee": self.f3_cert_fee.get(),
                "reg_fine_fee": self.f3_reg_fine_fee.get(),
                "land_survey_fee": self.f3_land_survey_fee.get(),
                "build_survey_fee": self.f3_build_survey_fee.get(),
                "fine_fee": self.f3_fine_fee.get(),
                "other_fee": self.f3_other_fee.get(),
                "refund_fee": self.f3_refund_fee.get(),
                "doc_type_reg": self.f3_doc_type_reg.get(),
                "doc_type_sur": self.f3_doc_type_sur.get(),
                "doc_type_bld": self.f3_doc_type_bld.get(),
                "doc_type_oth": self.f3_doc_type_oth.get(),
                "copy_count": self.f3_copy_count.get(),
                "pay_cash": self.f3_pay_cash.get(),
                "pay_check": self.f3_pay_check.get(),
                "check_mail": self.f3_check_mail.get(),
                "check_self": self.f3_check_self.get(),
                "delegate_agree": self.f3_delegate_agree.get(),
                "receiver": self.f3_receiver.get(),
                "note": self.f3_note.get(),
                "notify_by_phone": self.f3_notify_by_phone.get(),
                "notify_by_doc": self.f3_notify_by_doc.get(),
                "notify_person": self.f3_notify_person.get(),
                "notify_date": self.f3_notify_date.get(),
            },
            "form5": {
                "agency": self.f5_agency.get(),
                "year": self.f5_year.get(),
                "date_y": self.f5_date_y.get(),
                "date_m": self.f5_date_m.get(),
                "date_d": self.f5_date_d.get(),
                "case_y": self.f5_case_y.get(),
                "case_word": self.f5_case_word.get(),
                "case_no": self.f5_case_no.get(),
                "section": self.f5_section.get(),
                "building_count": self.f5_building_count.get(),
                "number_count": self.f5_number_count.get(),
                "has_vector": self.f5_has_vector.get(),
                "draw_date": self.f5_draw_date.get(),
                "chk1": self.f5_chk1.get(),
                "chk2": self.f5_chk2.get(),
                "chk3": self.f5_chk3.get(),
                "chk4": self.f5_chk4.get(),
                "chk5": self.f5_chk5.get(),
                "bld_no": self.f5_bld_no.get(),
                "note": self.f5_note.get(),
            },
            "form6": {
                "agency_type": self.f6_agency_type.get(),
                "court_name": self.f6_court_name.get(),
                "doc_no": self.f6_doc_no.get(),
                "county": self.f6_county.get(),
                "town": self.f6_town.get(),
                "section": self.f6_section.get(),
                "sub_section": self.f6_sub_section.get(),
                "land_no": self.f6_land_no.get(),
                "year": self.f6_year.get(),
                "month": self.f6_month.get(),
                "day": self.f6_day.get(),
                "ampm": self.f6_ampm.get(),
                "hour": self.f6_hour.get(),
                "minute": self.f6_minute.get(),
                "instructions": self.f6_instructions.get(),
            }
        }

    def save_state(self):
        """立即儲存目前所有表單狀態至 app_config.json"""
        try:
            state = self.collect_all_states()
            self.app_config.update(state)
            save_app_config(self.app_config)
        except Exception:
            pass

# =========================================================================
    # 即時預覽（比照出納憑證黏存單程式：白紙卡片、照表單版面繪製）
    # 右側 Canvas 畫 A4 白紙（陰影＋標楷體），6 種表單各自照產出 Word 的
    # 表格列／欄版面繪製；資料與產出共用同一份 get_data_*，輸入即時反映。
    # =========================================================================
    PAPER_FONT = "DFKai-SB"  # 標楷體，預覽比照列印表單（與出納程式相同）

    def _on_preview_resize(self, _event=None):
        if getattr(self, "_preview_resize_job", None):
            try:
                self.after_cancel(self._preview_resize_job)
            except Exception:
                pass
        self._preview_resize_job = self.after(80, self._draw_preview)

    def refresh_preview(self):
        """更新右側照版面即時預覽並安排自動存檔（欄位輸入即時呼叫）。"""
        self._draw_preview()
        self.schedule_auto_save()

    def _current_preview_data(self):
        idx = self.current_template_idx.get()
        getter = {0: self.get_data_f4, 1: self.get_data_f1, 2: self.get_data_f3,
                  3: self.get_data_f2, 4: self.get_data_f5,
                  5: self.get_data_f6}.get(idx, self.get_data_f4)
        return idx, getter()

    def _draw_preview(self):
        canvas = getattr(self, "preview_canvas", None)
        if canvas is None:
            return
        try:
            if not canvas.winfo_exists():
                return
        except Exception:
            return
        width, height = canvas.winfo_width(), canvas.winfo_height()
        if width < 80 or height < 80:
            return
        canvas.delete("all")
        # A4 直式紙張，置中、留邊距，帶淡淡陰影（與出納程式相同做法）
        paper_w = min(width - 36, (height - 36) / 1.4142)
        paper_h = paper_w * 1.4142
        x0, y0 = (width - paper_w) / 2, (height - paper_h) / 2
        s = paper_w / 794.0  # 以 A4 794px 寬為基準縮放
        canvas.create_rectangle(x0 + 4, y0 + 5, x0 + paper_w + 4, y0 + paper_h + 5,
                                fill="#c9ccd1", outline="")
        canvas.create_rectangle(x0, y0, x0 + paper_w, y0 + paper_h,
                                fill="white", outline="#b6b9bf")
        paper = _PaperPreview(canvas, x0, y0, s, self.PAPER_FONT)
        try:
            idx, d = self._current_preview_data()
            drawer = {0: self._preview_dispatch, 1: self._preview_fee_refund,
                      2: self._preview_yi_refund, 3: self._preview_reschedule,
                      4: self._preview_building, 5: self._preview_commission}[idx]
            drawer(paper, d)
        except Exception:
            # 預覽繪製失敗不能影響填寫／產出；紙上提示改按刷新
            paper.text(397, 120, "預覽暫時無法繪製，請按「立即刷新預覽」", 14)

    # ---------- 派車單（照範本表格列／欄） ----------
    def _preview_dispatch(self, p, d):
        title = d.get('title', '').strip() or '南投縣草屯地政事務所'
        section = d.get('section', '').strip() or '第二課'
        job_title = d.get('job_title', '').strip() or '測量員'
        applicant = d.get('applicant', '').strip()
        driver = d.get('driver', '').strip()
        license_no = d.get('license_no', '').strip()
        passengers = list(d.get('passengers') or [])
        y, m, day = d.get('year', '').strip(), d.get('month', '').strip(), d.get('day', '').strip()
        dt, rt = d.get('depart_time', '').strip(), d.get('return_time', '').strip()
        if y and m and day:
            if dt and rt:
                time_text = f"{y}年{m}月{day}日{dt}至{y}年{m}月{day}日{rt}"
            elif dt:
                time_text = f"{y}年{m}月{day}日{dt}"
            elif rt:
                time_text = f"至{y}年{m}月{day}日{rt}"
            else:
                time_text = f"{y}年{m}月{day}日"
        else:
            time_text = ""
        tc3_label = "第一課長" if section == "第一課" else "第三課長"
        fuel = d.get('fuel_liter', '').strip()
        liter_text = (f"{fuel} 公升" if fuel and not fuel.endswith("公升")
                      else (fuel or "        公升"))
        mileage = d.get('mileage', '').strip()
        mileage_text = f"{mileage} 公里" if mileage and not mileage.endswith("公里") else mileage

        # 欄寬／列高／垂直合併照範本 4_派車單_空白範本.docx 實際結構：
        # grid 14 欄（33,61,21,33,115,14,2,23,58,26,9,39,6,87 pt）等比縮放至 682，
        # 列高照 doc_generator row_heights_dxa（60,112,41x3,31x4,32,32,34,32,35x4,66 pt），
        # fill_to 等比放大撐滿紙面。申請人／課長簽核／共同用車人員／經辦員／
        # 行車記錄在範本皆為垂直合併（vMerge），只畫一次、標籤直式排列。
        L = {"align": "center", "size": 14}
        V = {"align": "center", "size": 14}
        SK = {"skip": True}
        rows = [
            (60, [(682, f"{title}派車單", {"align": "center", "size": 18, "bold": True})]),
            (112, [(43, "單\n位\n課\n長", L), (298, "", V),
                   (50, "主\n任\n核\n示", L), (291, "", V)]),
        ]
        for j, (label, value) in enumerate((("單　位", section), ("職　稱", job_title),
                                            ("姓　名", applicant))):
            if j == 0:
                rows.append((41, [(43, "申\n請\n人", dict(L, rowspan=3)), (106, label, L),
                                  (192, value, V),
                                  (50, "\n".join(tc3_label), dict(L, rowspan=3)),
                                  (120, "", dict(V, rowspan=3)),
                                  (50, "第\n二\n課\n長", dict(L, rowspan=3)),
                                  (121, "", dict(V, rowspan=3))]))
            else:
                rows.append((41, [(43, None, SK), (106, label, L), (192, value, V),
                                  (50, None, SK), (120, None, SK),
                                  (50, None, SK), (121, None, SK)]))
        for i in range(4):
            p1 = passengers[i * 2] if i * 2 < len(passengers) else ""
            p2 = passengers[i * 2 + 1] if i * 2 + 1 < len(passengers) else ""
            if i == 0:
                rows.append((31, [(43, "共\n同\n用\n車\n人\n員", dict(L, rowspan=4)),
                                  (149, p1, V), (149, p2, V),
                                  (50, "經\n辦\n員", dict(L, rowspan=4)),
                                  (291, "", dict(V, rowspan=4))]))
            else:
                rows.append((31, [(43, None, SK), (149, p1, V), (149, p2, V),
                                  (50, None, SK), (291, None, SK)]))
        rows += [
            (32, [(122, "用車日期", L), (560, time_text, {"align": "center", "size": 13})]),
            (32, [(122, "地　　點", L), (560, d.get('location', '').strip(), V)]),
            (34, [(122, "事　　由", L), (560, d.get('purpose', '').strip(),
                  {"align": "left", "size": 13})]),
            (32, [(122, "司機姓名", L), (239, driver, V), (150, "駕 照 號 碼", L),
                  (171, license_no, V)]),
            (35, [(43, "行\n車\n記\n錄", dict(L, rowspan=4)), (149, "出發行經地點", L),
                  (274, d.get('depart_route', '').strip(), V), (103, "里 程 表", L),
                  (113, d.get('start_mileage', '').strip(), V)]),
            (35, [(43, None, SK), (149, "返回行經地點", L),
                  (274, d.get('return_route', '').strip(), V), (103, "里 程 表", L),
                  (113, d.get('end_mileage', '').strip(), V)]),
            (35, [(43, None, SK), (149, "行駛公里數", L), (490, mileage_text, V)]),
            (35, [(43, None, SK), (149, "核發加油單", L), (167, liter_text, V),
                  (141, "領用人簽章", L), (182, "", V)]),
            (66, [(43, "備註", L), (639, d.get('note', '').strip(),
                  {"align": "left", "size": 13, "valign": "top"})]),
        ]
        p.table(56, 40, rows, fill_to=1083)

    # ---------- 地政規費退還申請書（17 列，與 Word 相同列高比例） ----------
    def _preview_fee_refund(self, p, d):
        box = doc_generator.box_char
        ref_tot = d.get('total_refund', '').strip()
        refund_disp = f"  {ref_tot}  " if ref_tot else "            "
        app_date = (f"{d.get('apply_year')} 年 {d.get('apply_month')} 月 {d.get('apply_day')} 日"
                    if d.get('apply_year') else "　　年　 　月　 　日")
        oth_desc = f" ({d.get('reason_other_desc', '')})" if d.get('reason_other') else ""

        def case_parts(on, yk, mk, dk, nk):
            if on:
                return (d.get(yk, '').strip() or '    ', d.get(mk, '').strip() or '  ',
                        d.get(dk, '').strip() or '  ', d.get(nk, '').strip() or '        ')
            return '    ', '  ', '  ', '        '

        sy, sm, sd, sno = case_parts(d.get('case_type_soil'), 'case_rec_y', 'case_rec_m',
                                     'case_rec_d', 'case_no_soil')
        by, bm, bd, bno = case_parts(d.get('case_type_build'), 'case_rec_y2', 'case_rec_m2',
                                     'case_rec_d2', 'case_no_build')
        t_case = (f"{box(d.get('case_type_soil', False))} {sy} 年 {sm} 月 {sd} 日草土字第 {sno} 號\n"
                  f"{box(d.get('case_type_build', False))} {by} 年 {bm} 月 {bd} 日草建字第 {bno} 號")

        def date_parts(on, yk, mk, dk):
            if on:
                return (d.get(yk, '').strip() or '   ', d.get(mk, '').strip() or '  ',
                        d.get(dk, '').strip() or '  ')
            return '   ', '  ', '  '

        ry, rm, rd = date_parts(d.get('has_reject_date'), 'reject_y', 'reject_m', 'reject_d')
        uy, um, ud = date_parts(d.get('has_survey_date'), 'survey_y', 'survey_m', 'survey_d')
        fee_items = [('reg_fee', '登記費'), ('land_survey_fee', '土地複丈費'),
                     ('supply_fee', '供應費（土地界標)'), ('cert_fee', '書狀費'),
                     ('build_survey_fee', '建物測量費'), ('fine_fee', '罰鍰'), ('other_fee', '其他')]
        parts = []
        for k, name in fee_items:
            v = d.get(k, '')
            has = bool(v and str(v) != '0')
            parts.append(f"{box(has)} {name} {v if has else '    '} 元")
        t_fee = "    ".join(parts[:3]) + "\n" + "   ".join(parts[3:6]) + "   " + parts[6]

        del_agree = d.get('delegate_agree', '')
        if del_agree is True or del_agree in ('agree', 'True', 'true'):
            c_agree, c_disagree = "☑", "□"
        elif del_agree is False or del_agree in ('disagree', 'False', 'false'):
            c_agree, c_disagree = "□", "☑"
        else:
            c_agree = c_disagree = "□"
        agent_name = d.get('agent_name', '').strip()
        agent_disp = f"  {agent_name}  " if agent_name else "                "
        t_del = (f"本案委任{agent_disp}代理，\n{c_agree} 並同意    {c_disagree} 但不同意\n"
                 f"以代理人為受領人。\n\n申請人簽章：")
        t_rec = f"茲收到退還地政規費現金\n新臺幣{refund_disp}元整無訛。\n\n具領人:\n中華民國      年    月   日"

        C = {"align": "center", "size": 12.5}
        Lf = {"align": "left", "size": 12}
        BIG = {"align": "center", "size": 15, "bold": True}
        # 欄寬比例照 Word row_widths（dxa/10410*682），列高照 Word row_heights 等比放大
        rows = [
            (50, [(682, "地政規費退還申請書", {"align": "center", "size": 19, "bold": True})]),
            (40, [(104, "受文機關", C), (275, d.get('target_agency', '南投縣草屯地政事務所'), Lf),
                  (93, "申請日期", C), (210, app_date, C)]),
            (48, [(104, "申請退費金額", dict(C, bold=True)),
                  (578, f"總計新臺幣{refund_disp}元整", BIG)]),
            (40, [(104, "申請退費原因", C),
                  (578, f"{box(d.get('reason_reject', False))} 案件駁回    "
                        f"{box(d.get('reason_withdraw', False))} 案件撤回    "
                        f"{box(d.get('reason_other', False))} 其他依法令應予退還{oth_desc}", Lf)]),
            (56, [(104, "原申請案號", C), (306, t_case, {"align": "left", "size": 11}),
                  (141, f"{box(d.get('has_reject_date', False))} 駁（撤）回日期：\n{ry} 年 {rm} 月 {rd} 日",
                   {"align": "left", "size": 10.5}),
                  (131, f"{box(d.get('has_survey_date', False))} 已現場施測日期：\n{uy} 年 {um} 月 {ud} 日",
                   {"align": "left", "size": 10.5})]),
            (56, [(104, "退還種類", C), (578, t_fee, {"align": "left", "size": 11.5})]),
            (40, [(104, "退還方式", C),
                  (578, f"{box(d.get('pay_cash', False))} 領取現金    "
                        f"{box(d.get('pay_check', False))} 領取支票："
                        f"{box(d.get('check_mail', False))} 郵寄（自行檢附回郵信封）    "
                        f"{box(d.get('check_self', False))} 親自領取",
                   {"align": "left", "size": 11.5})]),
            (40, [(104, "附繳證件", C),
                  (578, f"{box(d.get('doc_receipt', False))} 收據第一聯正本，計 "
                        f"{d.get('receipt_count', '').strip() or '   '} 張    "
                        f"{box(d.get('doc_other', False))} 其他    "
                        f"{box(d.get('doc_idcard', False))} 申請人身分證明文件 "
                        f"{d.get('idcard_count', '').strip() or '   '} 張",
                   {"align": "left", "size": 11.5})]),
            (40, [(104, "申請人\n（繳款人）", C), (113, "姓名", C), (99, "身分證字號", C),
                  (187, "住址", C), (99, "聯絡電話", C), (80, "簽章", C)]),
            (44, [(104, "申請人", C), (113, d.get('app_name', ''), C), (99, d.get('app_id', ''), C),
                  (187, d.get('app_addr', ''), {"align": "left", "size": 11.5}),
                  (99, d.get('app_tel', ''), C), (80, "", C)]),
            (44, [(104, "代理人", C), (113, d.get('agent_name', ''), C),
                  (99, d.get('agent_id', ''), C),
                  (187, d.get('agent_addr', ''), {"align": "left", "size": 11.5}),
                  (99, d.get('agent_tel', ''), C), (80, "", C)]),
            (78, [(104, "委任關係", C), (243, t_del, {"align": "left", "size": 11.5, "valign": "top"}),
                  (93, "領訖人\n簽章", C),
                  (242, t_rec, {"align": "left", "size": 11.5, "valign": "top"})]),
            (64, [(104, "備註", C),
                  (578, "退費方式1.申請人(即收據上之繳款人)親自持身分證、印章及收據正本，填具本退費申請書向本所4號收費櫃檯辦理。\n"
                        "退費方式2.申請人(即收據上之繳款人)委託他人辦理時，請填具本退費申請書，受託人持雙方（委託人及受託人）身分證、印章及收據正本向本所4號收費櫃檯辦理。",
                   {"align": "left", "size": 10.5, "valign": "top"})]),
            (68, [(104, "說明", C),
                  (578, d.get('desc_text', ''), {"align": "left", "size": 11, "valign": "top"})]),
            (48, [(179, "核定退還規費總額", dict(C, bold=True)),
                  (503, f"新臺幣{refund_disp}元整", BIG)]),
            (38, [(136, t, C) for t in ("承辦人", "課長", "會辦人員", "核定", "退費人員")]
                 + [(2, "", C)]),
            (84, [(136, "", C)] * 5 + [(2, "", C)]),
        ]
        p.table(56, 40, rows, fill_to=1083)

    # ---------- 溢繳地政規費退還簽辦單（10 列＋附註） ----------
    def _preview_yi_refund(self, p, d):
        box = doc_generator.box_char
        fmt = doc_generator.format_fee_item
        agency = d.get('target_agency', '').strip() or '南投縣草屯地政事務所'
        title_text = agency if agency.endswith('溢繳地政規費退還簽辦單') \
            else f"{agency}溢繳地政規費退還簽辦單"
        ay = d.get('apply_y', '').strip() or '      '
        am = d.get('apply_m', '').strip() or '    '
        ad = d.get('apply_d', '').strip() or '    '
        c_word = d.get('case_word', '草土').strip()
        c_no = d.get('case_no', '').strip() or '              '
        payer = d.get('payer', '').strip() or '              '
        agent = d.get('agent', '').strip() or '              '
        sub_agent = d.get('sub_agent', '').strip() or '              '
        rec_word = d.get('rec_word', '').strip()
        rec_no = d.get('rec_no', '').strip() or '              '
        t1 = (f"{ay} 年  {am}  月  {ad} 日收件  {c_word}  字第 {c_no}  號\n"
              f"繳款人：{payer}        代理人：{agent}        複代理人：{sub_agent}\n"
              f"規費收據號碼：{rec_word or '      '}  字第  {rec_no}  號")

        def fee(key):
            v = d.get(key, '').strip()
            return v, bool(v and str(v) != '0')

        reg, chk_reg = fee('reg_fee')
        cert, chk_cert = fee('cert_fee')
        reg_fine, chk_rf = fee('reg_fine_fee')
        land, chk_land = fee('land_survey_fee')
        bld, chk_bld = fee('build_survey_fee')
        fine, chk_fine = fee('fine_fee')
        other, chk_oth = fee('other_fee')
        oth_s = f"■其他 {other} 元" if chk_oth else "□其他         "
        t2 = (f"{fmt(chk_reg, '登記費', reg)}    {fmt(chk_cert, '書狀費', cert)}\n"
              f"{fmt(chk_rf, '登記費罰鍰', reg_fine)}    {fmt(chk_land, '土地複丈費', land)}\n"
              f"{fmt(chk_bld, '建物測量費', bld)}    {fmt(chk_fine, '罰鍰', fine)}  {oth_s}")
        copy_cnt = d.get('copy_count', '').strip()
        copy_disp = f"  {copy_cnt}  " if copy_cnt else "      "
        t3 = (f"為退還  {payer}  所溢繳之地政規費，茲檢送原\n"
              f"{box(d.get('doc_type_reg', False))} 土地登記        "
              f"{box(d.get('doc_type_sur', False))} 土地複丈        "
              f"{box(d.get('doc_type_bld', False))} 建物測量        "
              f"{box(d.get('doc_type_oth', False))} 其他\n"
              f"申請書及規費收據第二聯影本{copy_disp}份，並已通知申請人（或代理人）附繳文件，移請退費人員辦理退費。")
        del_agree = d.get('delegate_agree', '')
        c_agree = "☑" if del_agree == 'agree' else "□"
        c_disagree = "☑" if del_agree == 'disagree' else "□"
        t5_del = (f"本案委任  {agent}  代理，\n{c_agree} 並同意    {c_disagree} 但不同意    以代理人為受領人。\n\n申請人簽章：")
        fee_val = d.get('refund_fee', '').strip()
        fee_disp = fee_val if fee_val and str(fee_val) != '0' else '          '
        recv_str = d.get('receiver', '').strip() or '              '
        t5_rec = (f"茲收到退還地政規費現金新臺幣  {fee_disp}  元整無訛。\n\n"
                  f"具領人:  {recv_str}\n中華民國          年        月        日")
        if fee_val and str(fee_val) != '0':
            zh_fee = doc_generator.num_to_chinese_currency(fee_val)
            t7 = f"新 臺 幣     {fee_val}     元 整 （{zh_fee}）"
        else:
            t7 = "新 臺 幣                  元 整 （                    ）"
        notify_p = d.get('notify_person', '').strip()
        notify_d = d.get('notify_date', '').strip()
        notify_str = f"{notify_p}  {notify_d}" if (notify_p or notify_d) else ""
        t9_notify = (f"{box(d.get('notify_by_phone', False))} 電話通知  "
                     f"{box(d.get('notify_by_doc', False))} 發文通知\n通知人員簽章及日期：\n{notify_str}")

        # 照產出 Word 實際版面（doc_generator）：邊界左右 12mm、表寬 7.32 吋，
        # 欄寬與列高（pt）照 Word 設定換算紙面座標，表格不撐滿整頁，
        # 附註在表格下方、頁面下半部留白，與產出 Word 相同。
        C = {"align": "center", "size": 11.5, "bold": True}
        Lf = {"align": "left", "size": 11}
        title_size = 14 if len(title_text) > 25 else (15 if len(title_text) > 22 else 16)
        rows = [
            (51, [(703, title_text, {"align": "center", "size": title_size, "bold": True})]),
            (85, [(106, "申請案號", C), (597, t1, Lf)]),
            (75, [(106, "退還種類", C), (597, t2, Lf)]),
            (83, [(703, t3, Lf)]),
            (45, [(106, "退還方式", C),
                  (597, f"{box(d.get('pay_cash', False))} 領取現金    "
                        f"{box(d.get('pay_check', False))} 領取支票："
                        f"{box(d.get('check_mail', False))} 郵寄（自行檢附回郵信封）        "
                        f"{box(d.get('check_self', False))} 親自領取", Lf)]),
            (107, [(106, "委任關係", C),
                   (280, t5_del, {"align": "left", "size": 11, "valign": "top"}),
                   (72, "領訖人\n簽章", C),
                   (245, t5_rec, {"align": "left", "size": 10.5, "valign": "top"})]),
            (48, [(106, "備註", C), (597, d.get('note', ''), {"align": "left", "size": 10.5})]),
            (56, [(154, "核定退還規費", C),
                  (549, t7, {"align": "center", "size": 14, "bold": True})]),
            (37, [(202, "第二課承辦\n及決行人員", {"align": "center", "size": 11, "bold": True}),
                  (184, "退費通知", {"align": "center", "size": 11, "bold": True}),
                  (144, "會辦人員", {"align": "center", "size": 11, "bold": True}),
                  (173, "退費人員", {"align": "center", "size": 11, "bold": True})]),
            (101, [(202, "", Lf), (184, t9_notify, {"align": "center", "size": 9.5, "valign": "top"}),
                   (144, "", Lf), (173, "", Lf)]),
        ]
        y = p.table(46, 38, rows)
        notes = ["註1：本簽辦單應以收文方式辦理。",
                 "註2：申領退還地政規費，申請人（或代理人）應檢具自行收納款項統一收據第一聯正本辦理，如因收據遺失並檢具切結書或於備註欄切結。",
                 "正本：本所收費員    副本：本所承辦員"]
        ny = y + 6
        for note in notes:
            p.text(46, ny, note, 9, anchor="nw", wrap=703, justify="left")
            ny += len(p._wrap_lines(note, 9, False, 703)) * 15 + 3

    # ---------- 改期複丈簽呈（公文版面：右上案類別＋標題＋內文） ----------
    def _preview_reschedule(self, p, d):
        box = doc_generator.box_char
        top_items = [f"{box(d.get('type_land', False))} 土地複丈",
                     f"{box(d.get('type_build', False))} 建物複丈",
                     f"{box(d.get('type_court', False))} 法院囑託",
                     f"{box(d.get('type_other', False))} "
                     f"{d.get('type_other_desc', '') if d.get('type_other') else '　　　'}"]
        # 右上案類別不畫表格框線，文字留在原本相對位置
        # （原表格 x=588、列高 34、文字左內距 7，逐列置中）
        for i, t in enumerate(top_items):
            p.text(595, 61 + i * 34, t, 11.5, anchor="w", justify="left")
        # 簽呈內容整體上移（標題與內文），簽核／日期維持頁面下方
        p.text(397, 204, "簽  呈", 28, bold=True)
        ry = d.get('rec_y', '').strip() or '     '
        rm = d.get('rec_m', '').strip() or '   '
        rd = d.get('rec_d', '').strip() or '   '
        rno = d.get('rec_no', '').strip() or '         '
        sy = d.get('sur_y', '').strip() or '     '
        sm = d.get('sur_m', '').strip() or '   '
        sd = d.get('sur_d', '').strip() or '   '
        rec_word = d.get('rec_word', '').strip()
        if not rec_word:
            rec_word = '草土' if d.get('rec_soil') else ('草建' if d.get('rec_build') else '')
        rec_prefix = f"收件{rec_word}字第" if rec_word else "收件第"
        x, w = 76, 642
        y = 262
        y = p.paragraph(x, y, w, f"查本所　{ry} 年　{rm} 月　{rd} 日{rec_prefix}　{rno} 號\n"
                                 f"案件受指派於　{sy} 年　{sm} 月　{sd} 日前往實地複丈。", 15)
        reasons = [(d.get('r_rain', False), "因是日遇雨天，無法實地測量作業。"),
                   (d.get('r_complex', False), "因土地界址複雜，無法完成作業。"),
                   (d.get('r_vast', False), "因土地面積遼闊，無法完成作業。"),
                   (d.get('r_obstacle', False), "因現場有障礙物，無法完成作業。"),
                   (d.get('r_toolong', False), "因會勘時間過長，無法完成作業。")]
        for chk, text in reasons:
            y = p.paragraph(x, y + 6, w, f"{box(chk)} {text}", 15)
        other = (f"☑ 因 {d.get('r_other_desc', '')}，無法完成作業。" if d.get('r_other')
                 else "□ 因　　　　　　　　　，無法完成作業。")
        y = p.paragraph(x, y + 6, w, other, 15)
        p.text(x + w, y + 34, "謹請鈞長改定日期辦理複丈", 15, anchor="ne")
        p.text(x + w - 40, y + 72, "謹  呈", 15, anchor="ne")
        ny = d.get('new_y', '').strip() or '     '
        nm = d.get('new_m', '').strip() or '   '
        nd = d.get('new_d', '').strip() or '   '
        np_ = d.get('new_period', '').strip() or '  '
        nh = d.get('new_hour', '').strip() or '   '
        y = p.paragraph(x, y + 118, w,
                        f"擬辦：一、另排定於　{ny} 年　{nm} 月　{nd} 日　{np_} 午　{nh} 時。\n"
                        f"　　　二、俟核定後再據以辦理相關事宜。", 15)
        # 簽核欄（Word 為透明無框線，預覽同樣不畫框，只留標題與批核空白）
        sign_y = max(y + 30, 880)
        for i, t in enumerate(("測量員", "課長", "秘書", "主任")):
            p.text(x + 80 + i * 160, sign_y, t, 14, bold=True)
        p.text(x + w, 1062,
               f"中華民國 {d.get('sign_y', '')} 年 {d.get('sign_m', '')} 月 {d.get('sign_d', '')} 日",
               13, anchor="e")

    # ---------- 建物檢查表（標題＋填表日期＋10 列） ----------
    def _preview_building(self, p, d):
        agency = d.get('title_agency', '南投縣草屯地政事務所').strip() or '南投縣草屯地政事務所'
        year = d.get('year', '115').strip() or '115'
        p.text(397, 88, f"{agency}{year}年度新成屋三維圖資檢查表", 18, bold=True)
        date_y, date_m, date_d = (d.get('date_y', '').strip(), d.get('date_m', '').strip(),
                                  d.get('date_d', '').strip())
        date_str = (f"填表日期: {date_y} 年 {date_m} 月 {date_d} 日"
                    if (date_y or date_m or date_d) else "填表日期:     年    月    日")
        p.text(86, 118, date_str, 13, anchor="w")
        case_y = d.get('case_y', '').strip()
        case_word = d.get('case_word', '草建').strip() or '草建'
        case_no = d.get('case_no', '').strip()
        case_full = f"{case_y}年{case_word}{case_no}" if (case_y or case_no) else ""
        section = d.get('section', '').strip()
        sec_str = f"{section}段" if section and not section.endswith("段") else (section or "")
        bld_cnt = d.get('building_count', '1').strip() or '1'
        no_cnt = d.get('number_count', '1').strip() or '1'
        has_vec = d.get('has_vector', '').strip()
        vec_box = "■是□否" if has_vec == 'yes' else ("□是■否" if has_vec == 'no' else "□是□否")
        info = "\n".join([
            f"收件案號: {case_full}(建物標示圖案件請填寫流水編)",
            f"地段:{sec_str}",
            f"棟數:{bld_cnt}",
            f"建號數:{no_cnt}",
            f"地籍測量實施規則第282條之2及第282條之3案件是否檢附向量檔  {vec_box}",
            f"未檢附向量檔案件自行繪製完成日期:{d.get('draw_date', '').strip()}",
        ])
        check_items = [("1.建物平面圖各樓層相對位置是否正確", d.get('chk1', True)),
                       ("2.建物位置是否正確", d.get('chk2', True)),
                       ("3.建物樓高是否正確", d.get('chk3', True)),
                       ("4.建物屬性是否正確(樓層、結構、門牌…)", d.get('chk4', True)),
                       ("5.是否確實完成三維化作業(檢附三維模型畫面)", d.get('chk5', True))]
        bld_no = d.get('bld_no', '').strip()
        note_lines = ["※如有特殊情形請詳列於備註欄。",
                      f"建號: ( {bld_no} )登畢後填寫" if bld_no else "建號: (      )登畢後填寫"]
        if d.get('note', '').strip():
            note_lines.append(d.get('note', '').strip())
        # 照產出 Word 實際版面（doc_generator）：邊界 20mm、表寬 170mm，
        # 欄寬照範本 grid [1260,1841,3343,3184]、列高照範本 twips 換算，
        # 表格不撐滿整頁（簽核欄後下半部留白），與產出 Word 相同。
        C = {"align": "center", "size": 13, "bold": True}
        L13 = {"align": "center", "size": 13}
        rows = [
            (140, [(642, info, {"align": "left", "size": 12, "valign": "top"})]),
            (30, [(642, "檢查內容", C)]),
        ]
        for label, is_yes in check_items:
            rows.append((30, [(642, f" {label}",
                               {"align": "left", "size": 12,
                                "right_value": "■是□否" if is_yes else "□是■否"})]))
        rows += [
            (50, [(84, "備註", L13),
                  (558, "\n".join(note_lines), {"align": "left", "size": 11.5, "valign": "top"})]),
            (33, [(207, "承辦員", L13), (223, "檢查人員", L13), (212, "課長", L13)]),
            (107, [(207, "年   月   日", {"align": "right", "size": 12, "valign": "bottom"}),
                   (223, "年   月   日", {"align": "right", "size": 12, "valign": "bottom"}),
                   (212, "年   月   日", {"align": "right", "size": 12, "valign": "bottom"})]),
        ]
        p.table(76, 136, rows)

    # ---------- 囑託事項表（7 列，機關不寫死） ----------
    def _preview_commission(self, p, d):
        lb = doc_generator._commission_labels(d)
        loc_text = d.get('location_text', '').strip()
        if not loc_text:
            parts = []
            county = d.get('county', '南投縣').strip()
            town = d.get('town', '草屯鎮').strip()
            sec = d.get('section', '').strip()
            subsec = d.get('sub_section', '').strip()
            lno = d.get('land_no', '').strip()
            if county:
                parts.append(county)
            if town:
                parts.append(town)
            if sec:
                parts.append(sec if sec.endswith("段") else sec + "段")
            if subsec:
                parts.append(subsec if subsec.endswith("小段") else subsec + "小段")
            if lno:
                parts.append(lno if lno.endswith("地號") else lno + "地號")
            loc_text = " ".join(parts)
        time_text = d.get('time_text', '').strip()
        if not time_text:
            y, m, day = d.get('year', '').strip(), d.get('month', '').strip(), d.get('day', '').strip()
            ampm, hr, mi = d.get('ampm', '').strip(), d.get('hour', '').strip(), d.get('minute', '').strip()
            if y or m or day:
                time_text = f"{y} 年 {m} 月 {day} 日{' ' + ampm + ' ' if ampm else ' '}{hr} 時 {mi} 分"
        instructions = d.get('instructions', '').strip()
        inst_text = f"{lb['inst_head']} :" + (f"\n{instructions}" if instructions else "")
        C = {"align": "center", "size": 13}
        Lf = {"align": "left", "size": 13}
        rows = [
            (64, [(642, lb['title'], {"align": "center", "size": 17, "bold": True})]),
            (48, [(94, lb['name_label'], C), (206, lb['agency_name'], C),
                  (94, "囑託文號", C), (248, d.get('doc_no', '').strip(), C)]),
            (48, [(94, "坐落地號", C), (548, loc_text, Lf)]),
            (48, [(94, "時間", C), (548, time_text, Lf)]),
            (330, [(642, "說明略圖(點之記) :", {"align": "left", "size": 13, "valign": "top"})]),
            (300, [(642, inst_text, {"align": "left", "size": 13, "valign": "top"})]),
            (84, [(642, f"{lb['sig_label'].replace('  ', ' ')}　　　　簽章\n鑑 測 人 員　　　　簽章",
                   {"align": "right", "size": 13, "valign": "bottom"})]),
        ]
        p.table(76, 52, rows, fill_to=1083)

    def generate_report(self):
        """產製 Word 報表"""
        self.save_state()
        idx = self.current_template_idx.get()
        
        # 1. 表單日期合理化與收件<填表日期檢核
        is_valid, should_proceed, msg = self.validate_and_check_dates(idx)
        if not is_valid:
            messagebox.showerror("日期不合理提醒", f"⚠️ 表單日期檢核未通過：\n\n{msg}\n\n請更正後再產製報表！")
            return
        if should_proceed == "confirm_needed":
            res = messagebox.askyesno("日期檢核提醒", f"{msg}\n\n請問是否確認此日期並繼續產製 Word 報表？")
            if not res:
                return

        now_str = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        
        try:
            if idx == 0:
                d = self.get_data_f4()
                self.record_recent_purpose(self.f4_purpose.get())
                sec = d.get('section', '').strip()
                applicant = d.get('applicant', '').strip() or '空白'
                default_name = f"派車單_{sec}_{applicant}_{now_str}.docx"
                file_path = os.path.join(OUTPUT_DIR, default_name)
                doc_generator.generate_dispatch_doc(d, file_path)
                doc_title = "派車單"

            elif idx == 1:
                d = self.get_data_f1()
                app_name = d.get('app_name', '').strip() or '本人親填'
                default_name = f"地政規費退還申請書_{app_name}_{now_str}.docx"
                file_path = os.path.join(OUTPUT_DIR, default_name)
                doc_generator.generate_fee_refund_doc(d, file_path)
                doc_title = "地政規費退還申請書"

            elif idx == 2:
                d = self.get_data_f3()
                payer = d.get('payer', '').strip() or '民眾親填'
                case_no = d.get('case_no', '').strip()
                prefix = f"溢繳地政規費退還簽辦單_{case_no}_{payer}" if case_no else f"溢繳地政規費退還簽辦單_{payer}"
                default_name = f"{prefix}_{now_str}.docx"
                file_path = os.path.join(OUTPUT_DIR, default_name)
                doc_generator.generate_yi_refund_doc(d, file_path)
                doc_title = "溢繳地政規費退還簽辦單"

            elif idx == 3:
                d = self.get_data_f2()
                rec_no = d.get('rec_no', '案件')
                rec_word = d.get('rec_word', '')
                prefix = f"改期複丈簽呈_{rec_word}字第{rec_no}號" if rec_word else f"改期複丈簽呈_{rec_no}號"
                default_name = f"{prefix}_{now_str}.docx"
                file_path = os.path.join(OUTPUT_DIR, default_name)
                doc_generator.generate_survey_reschedule_doc(d, file_path)
                doc_title = "改期複丈簽呈"

            elif idx == 4:
                d = self.get_data_f5()
                bld_no = d.get('bld_no', '').strip()
                case_no = d.get('case_no', '').strip()
                id_str = bld_no if bld_no else (case_no if case_no else '新成屋')
                default_name = f"建物檢查表_{id_str}_{now_str}.docx"
                file_path = os.path.join(OUTPUT_DIR, default_name)
                doc_generator.generate_building_check_doc(d, file_path)
                doc_title = "建物檢查表"

            elif idx == 5:
                d = self.get_data_f6()
                court = d.get('court_name', '').strip()
                if court and court not in self._courts:
                    self._courts.append(court)
                    self._save_courts()
                    if hasattr(self, 'f6_court_combo'):
                        self.f6_court_combo['values'] = self._courts
                sec = d.get('section', '').strip()
                lno = d.get('land_no', '').strip()
                loc_id = f"{sec}{lno}號" if (sec or lno) else "現場囑託"
                agency_type = d.get('agency_type', '法院')
                if agency_type == "鎮公所調解委員會":
                    doc_title = "鎮公所調解委員會囑託事項表"
                elif agency_type == "法院":
                    doc_title = "法院囑託事項表"
                else:
                    doc_title = "囑託事項表"
                default_name = f"{doc_title}_{loc_id}_{now_str}.docx"
                file_path = os.path.join(OUTPUT_DIR, default_name)
                doc_generator.generate_court_commission_doc(d, file_path)

            self.last_generated_file = file_path
            self.btn_open_file.configure(state="normal")
            self.status_lbl.config(text=f"✅ 已成功產製：{os.path.basename(file_path)}")
            
            res = messagebox.askyesno("產製成功", f"【{doc_title}】已成功產製！\n\n儲存路徑：\n{file_path}\n\n是否立即用 Word 開啟此檔案檢視？")
            if res:
                self.open_last_file()

        except Exception as e:
            messagebox.showerror("產製失敗", f"產製 Word 檔案時發生錯誤：\n{str(e)}")

    def open_last_file(self):
        if self.last_generated_file and os.path.exists(self.last_generated_file):
            try:
                os.startfile(self.last_generated_file)
            except Exception as e:
                messagebox.showerror("開啟失敗", f"無法開啟檔案：{str(e)}")
        else:
            messagebox.showwarning("警告", "尚未產製檔案或檔案不存在。")

    def open_output_dir(self):
        try:
            os.startfile(OUTPUT_DIR)
        except Exception as e:
            messagebox.showerror("開啟失敗", f"無法開啟輸出目錄：{str(e)}")

if __name__ == "__main__":
    app = ReportApp()
    app.mainloop()
