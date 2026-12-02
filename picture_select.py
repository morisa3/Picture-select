#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
照片選取填表工具 (Picture Select)

用途：一邊看照片、一邊把照片名稱(不含副檔名)填入 Excel 的「遠照 / 近照」欄位。
  - 缺失          : 遠照欄 = 目前照片, 近照欄 = 連號照片 (預設 +1)
  - 良好/無法檢測  : 只填遠照欄

需求套件:  pip install pillow openpyxl
執行方式:  python picture_select.py
"""

import datetime
import json
import math
import os
import re
import shutil
import string
import sys
from collections import OrderedDict

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from PIL import Image, ImageOps, ImageTk
except ImportError:  # pragma: no cover
    sys.exit("缺少 Pillow，請先執行: pip install pillow openpyxl")
try:
    import openpyxl
    from openpyxl.cell.cell import MergedCell
    from openpyxl.utils import column_index_from_string, get_column_letter
except ImportError:  # pragma: no cover
    sys.exit("缺少 openpyxl，請先執行: pip install pillow openpyxl")

try:  # 選用：支援 iPhone HEIC
    import pillow_heif  # type: ignore

    pillow_heif.register_heif_opener()
    HEIF_EXTS = {".heic", ".heif"}
except ImportError:
    HEIF_EXTS = set()

APP_TITLE = "照片選取填表工具"
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"} | HEIF_EXTS
CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".picture_select.json")
MAX_IMAGE_SIDE = 4000  # 載入時先縮到此尺寸，加速顯示
IS_WIN = sys.platform.startswith("win")

COLOR_DONE_BOTH = "#d4f0d4"  # 遠照+近照都有 (缺失)
COLOR_DONE_FAR = "#dbe7ff"   # 只有遠照 (良好/無法檢測)
COLOR_USED_FILE = "#1a7f37"  # 已填入 Excel 的照片在清單中顯示綠色

SHORTCUTS = [
    ("瀏覽", ""),
    ("← / →  或  A / D", "上一張 / 下一張照片"),
    ("Home / End", "第一張 / 最後一張照片"),
    ("Enter / 雙擊", "進入資料夾"),
    ("Backspace / Alt+↑", "回上一層資料夾"),
    ("Ctrl+F", "篩選檔名 (Esc 離開輸入框)"),
    ("+ / - / 滾輪", "放大 / 縮小 (拖曳可平移)"),
    ("0 / 雙擊圖片", "符合視窗 / 100%"),
    ("Excel 列", ""),
    ("W / S", "上一列 / 下一列"),
    ("U", "跳到下一個未填的列"),
    ("填入", ""),
    ("Space", "缺失：遠照=本張，近照=連號，並跳下一列"),
    ("G", "良好/無法檢測：只填遠照，並跳下一列"),
    ("F", "只填遠照 (目前照片)"),
    ("N", "只填近照 (目前照片)"),
    ("L", "連號：依遠照值 ± 連號差 填入近照"),
    ("Delete", "清除本列 遠照/近照"),
    ("Ctrl+Z", "復原"),
    ("檔案", ""),
    ("Ctrl+O", "開啟 Excel"),
    ("Ctrl+S", "儲存 Excel"),
    ("F5", "重新整理資料夾"),
    ("F1", "顯示快捷鍵說明"),
]


# ----------------------------------------------------------------------------
# 工具函式
# ----------------------------------------------------------------------------
def natural_key(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


def shift_number(name, offset):
    """把檔名中「最後一段數字」加上 offset，保留前導 0。例: IMG_0099 +1 -> IMG_0100"""
    if not name:
        return None
    matches = list(re.finditer(r"\d+", name))
    if not matches:
        return None
    m = matches[-1]
    n = int(m.group()) + offset
    if n < 0:
        return None
    return name[: m.start()] + str(n).zfill(len(m.group())) + name[m.end():]


def parse_columns(spec):
    """'A:C, E, I-J' -> [1,2,3,5,9,10]；空字串回傳 None (代表全部)。"""
    spec = (spec or "").strip()
    if not spec:
        return None
    cols = []
    for part in re.split(r"[,，\s]+", spec):
        if not part:
            continue
        rng = re.split(r"[:\-~]", part)
        if len(rng) == 2:
            a, b = (column_index_from_string(x.strip().upper()) for x in rng)
            cols.extend(range(min(a, b), max(a, b) + 1))
        else:
            cols.append(column_index_from_string(part.strip().upper()))
    seen = set()
    return [c for c in cols if not (c in seen or seen.add(c))]


def cell_text(v):
    if v is None:
        return ""
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m-%d %H:%M") if (v.hour or v.minute) else v.strftime("%Y-%m-%d")
    if isinstance(v, datetime.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def is_text_input(widget):
    if isinstance(widget, str) or widget is None:
        return True  # 內部元件 (例如下拉選單)
    if isinstance(widget, (tk.Entry, tk.Spinbox)):
        return True
    if isinstance(widget, tk.Text):
        return str(widget.cget("state")) == "normal"
    return False


def list_drives():
    return [f"{d}:\\" for d in string.ascii_uppercase if os.path.exists(f"{d}:\\")]


# ----------------------------------------------------------------------------
# Excel 資料
# ----------------------------------------------------------------------------
class ExcelModel:
    def __init__(self):
        self.path = None
        self.wb = None          # 保留公式/格式，用來寫入與存檔
        self.wb_values = None   # data_only，用來顯示公式計算結果
        self.ws = None
        self.ws_values = None
        self.header_row = 1
        self.data = []          # data[r-1][c-1] 顯示用快取
        self.max_col = 0
        self.dirty = False

    @property
    def loaded(self):
        return self.wb is not None

    def load(self, path):
        ext = os.path.splitext(path)[1].lower()
        if ext == ".xls":
            raise ValueError("不支援舊版 .xls，請先在 Excel 另存為 .xlsx")
        keep_vba = ext == ".xlsm"
        self.wb = openpyxl.load_workbook(path, keep_vba=keep_vba)
        self.wb_values = openpyxl.load_workbook(path, data_only=True)
        self.path = path
        self.dirty = False

    @property
    def sheet_names(self):
        return self.wb.sheetnames if self.wb else []

    def select_sheet(self, name):
        self.ws = self.wb[name]
        self.ws_values = self.wb_values[name]
        rows = [list(r) for r in self.ws_values.iter_rows(values_only=True)]
        while rows and all(v is None or str(v).strip() == "" for v in rows[-1]):
            rows.pop()
        self.max_col = max((len(r) for r in rows), default=0)
        self.max_col = max(self.max_col, self.ws.max_column)
        for r in rows:
            r.extend([None] * (self.max_col - len(r)))
        self.data = rows

    def ensure_size(self, row, col):
        if col > self.max_col:
            for r in self.data:
                r.extend([None] * (col - self.max_col))
            self.max_col = col
        while len(self.data) < row:
            self.data.append([None] * self.max_col)

    def get(self, row, col):
        if 1 <= row <= len(self.data) and 1 <= col <= self.max_col:
            return self.data[row - 1][col - 1]
        return None

    def header(self, col):
        return cell_text(self.get(self.header_row, col)).replace("\n", " ")

    def set(self, row, col, value):
        cell = self.ws.cell(row=row, column=col)
        if isinstance(cell, MergedCell):
            raise ValueError(f"{get_column_letter(col)}{row} 是合併儲存格的一部分，無法寫入")
        cell.value = value
        self.ensure_size(row, col)
        self.data[row - 1][col - 1] = value
        self.dirty = True

    def data_rows(self):
        return range(self.header_row + 1, len(self.data) + 1)

    def save(self, backup=False):
        if backup and os.path.exists(self.path):
            base, ext = os.path.splitext(self.path)
            stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            shutil.copy2(self.path, f"{base}_備份_{stamp}{ext}")
        self.wb.save(self.path)
        self.dirty = False


# ----------------------------------------------------------------------------
# 看圖元件
# ----------------------------------------------------------------------------
class ImageViewer(ttk.Frame):
    def __init__(self, master, on_zoom_change=None):
        super().__init__(master)
        self.canvas = tk.Canvas(self, bg="#202124", highlightthickness=0, cursor="fleur")
        self.canvas.pack(fill="both", expand=True)
        self.on_zoom_change = on_zoom_change
        self.cache = OrderedDict()
        self.img = None
        self.path = None
        self.scale = None   # None = 符合視窗
        self.center = None  # 影像座標中的檢視中心
        self._tk = None
        self._drag = None
        self._after = None
        self.canvas.bind("<Configure>", lambda e: self._schedule())
        self.canvas.bind("<ButtonPress-1>", self._drag_start)
        self.canvas.bind("<B1-Motion>", self._drag_move)
        self.canvas.bind("<Double-Button-1>", lambda e: self.toggle_actual(e.x, e.y))
        self.canvas.bind("<MouseWheel>", self._wheel)
        self.canvas.bind("<Button-4>", lambda e: self.zoom_by(1.2, e.x, e.y))
        self.canvas.bind("<Button-5>", lambda e: self.zoom_by(1 / 1.2, e.x, e.y))

    # -- 載入 --------------------------------------------------------------
    def _open(self, path):
        if path in self.cache:
            self.cache.move_to_end(path)
            return self.cache[path]
        im = Image.open(path)
        try:
            im.draft("RGB", (MAX_IMAGE_SIDE, MAX_IMAGE_SIDE))  # JPEG 快速縮小解碼
        except Exception:
            pass
        im = ImageOps.exif_transpose(im)
        if im.mode not in ("RGB", "RGBA"):
            im = im.convert("RGBA" if "A" in im.getbands() else "RGB")
        im.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE))
        self.cache[path] = im
        while len(self.cache) > 8:
            self.cache.popitem(last=False)
        return im

    def preload(self, path):
        try:
            self._open(path)
        except Exception:
            pass

    def load(self, path):
        self.path = path
        self.scale = None
        self.center = None
        try:
            self.img = self._open(path) if path else None
        except Exception as exc:
            self.img = None
            self._message(f"無法開啟圖片\n{os.path.basename(path)}\n{exc}")
            return
        self.render()

    def clear(self, text=""):
        self.img = None
        self.path = None
        self._message(text)

    def _message(self, text):
        self.canvas.delete("all")
        w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
        self.canvas.create_text(w // 2, h // 2, text=text, fill="#9aa0a6", font=("", 14), justify="center")

    # -- 繪製 --------------------------------------------------------------
    def _schedule(self):
        if self._after:
            self.after_cancel(self._after)
        self._after = self.after(30, self.render)

    def fit_scale(self):
        w, h = max(self.canvas.winfo_width(), 1), max(self.canvas.winfo_height(), 1)
        iw, ih = self.img.size
        return min(w / iw, h / ih)

    def current_scale(self):
        if self.img is None:
            return 1.0
        return self.scale if self.scale is not None else self.fit_scale()

    def render(self):
        self._after = None
        if self.img is None:
            if self.path is None:
                self._message("請在左側選擇照片")
            return
        w, h = max(self.canvas.winfo_width(), 1), max(self.canvas.winfo_height(), 1)
        iw, ih = self.img.size
        s = self.current_scale()
        if self.scale is None or self.center is None:
            self.center = [iw / 2, ih / 2]
        cx, cy = self.center
        x0, y0 = cx - w / (2 * s), cy - h / (2 * s)
        bx0, by0 = max(0, int(x0)), max(0, int(y0))
        bx1, by1 = min(iw, math.ceil(x0 + w / s)), min(ih, math.ceil(y0 + h / s))
        self.canvas.delete("all")
        if bx1 > bx0 and by1 > by0:
            region = self.img.crop((bx0, by0, bx1, by1))
            dw = max(1, round((bx1 - bx0) * s))
            dh = max(1, round((by1 - by0) * s))
            resample = Image.BILINEAR if s < 1 else Image.NEAREST if s >= 3 else Image.BILINEAR
            region = region.resize((dw, dh), resample)
            self._tk = ImageTk.PhotoImage(region)
            self.canvas.create_image(round((bx0 - x0) * s), round((by0 - y0) * s), image=self._tk, anchor="nw")
        if self.on_zoom_change:
            self.on_zoom_change(s, self.scale is None)

    # -- 縮放 / 平移 --------------------------------------------------------
    def zoom_by(self, factor, ex=None, ey=None):
        if self.img is None:
            return
        w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
        if ex is None:
            ex, ey = w / 2, h / 2
        s = self.current_scale()
        if self.center is None:
            self.center = [self.img.width / 2, self.img.height / 2]
        ns = min(max(s * factor, 0.02), 20)
        ix = self.center[0] + (ex - w / 2) / s
        iy = self.center[1] + (ey - h / 2) / s
        self.center = [ix - (ex - w / 2) / ns, iy - (ey - h / 2) / ns]
        self.scale = ns
        self.render()

    def fit(self):
        self.scale = None
        self.render()

    def toggle_actual(self, ex=None, ey=None):
        if self.img is None:
            return
        if self.scale is None or abs(self.scale - 1) > 1e-6:
            self.zoom_by(1.0 / self.current_scale(), ex, ey)
        else:
            self.fit()

    def _wheel(self, e):
        self.zoom_by(1.2 if e.delta > 0 else 1 / 1.2, e.x, e.y)

    def _drag_start(self, e):
        self.canvas.focus_set()
        self._drag = (e.x, e.y)

    def _drag_move(self, e):
        if self.img is None or self._drag is None:
            return
        s = self.current_scale()
        if self.scale is None:
            self.scale = s
        dx, dy = e.x - self._drag[0], e.y - self._drag[1]
        self._drag = (e.x, e.y)
        self.center[0] -= dx / s
        self.center[1] -= dy / s
        self.render()


# ----------------------------------------------------------------------------
# 主程式
# ----------------------------------------------------------------------------
class App:
    def __init__(self, root):
        self.root = root
        self.cfg = self._load_config()
        self.model = ExcelModel()
        self.cwd = None             # 目前資料夾；"" 代表磁碟清單 (Windows)
        self.entries = []           # listbox 每一列對應 ("up"|"dir"|"img", path)
        self.images = []            # 目前資料夾所有圖片 (完整路徑)
        self.image_index = -1
        self.current_row = None
        self.undo_stack = []
        self.used = {}              # 照片名稱 -> ["5列遠照", ...]
        self.backup_done = False

        root.title(APP_TITLE)
        root.geometry(self.cfg.get("geometry", "1500x900"))
        root.minsize(1000, 600)
        self._init_vars()
        self._build_ui()
        self._bind_keys()
        root.protocol("WM_DELETE_WINDOW", self.on_close)

        root.after(50, self._place_sashes)
        root.after(100, self._restore_session)

    # ------------------------------------------------------------------ config
    def _load_config(self):
        try:
            with open(CONFIG_PATH, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def _save_config(self):
        try:
            w = self.main_pane.winfo_width()
            self.cfg.update(left_w=self.main_pane.sashpos(0), right_w=w - self.main_pane.sashpos(1),
                            view_ratio=round(self.center_pane.sashpos(0) / max(self.center_pane.winfo_height(), 1), 3))
        except tk.TclError:
            pass
        self.cfg.update(
            geometry=self.root.geometry(),
            folder=self.cwd or "",
            excel=self.model.path or "",
            sheet=self.sheet_var.get(),
            header_row=self.header_var.get(),
            far_col=self.far_var.get(),
            near_col=self.near_var.get(),
            offset=self.offset_var.get(),
            show_cols=self.show_cols_var.get(),
            auto_next_row=self.auto_next_row.get(),
            auto_next_img=self.auto_next_img.get(),
            backup=self.backup_var.get(),
            autosave=self.autosave_var.get(),
        )
        try:
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump(self.cfg, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _init_vars(self):
        c = self.cfg
        self.sheet_var = tk.StringVar(value=c.get("sheet", ""))
        self.header_var = tk.IntVar(value=c.get("header_row", 1))
        self.far_var = tk.StringVar(value=c.get("far_col", "I"))
        self.near_var = tk.StringVar(value=c.get("near_col", "J"))
        self.offset_var = tk.IntVar(value=c.get("offset", 1))
        self.show_cols_var = tk.StringVar(value=c.get("show_cols", ""))
        self.auto_next_row = tk.BooleanVar(value=c.get("auto_next_row", True))
        self.auto_next_img = tk.BooleanVar(value=c.get("auto_next_img", True))
        self.backup_var = tk.BooleanVar(value=c.get("backup", True))
        self.autosave_var = tk.BooleanVar(value=c.get("autosave", False))
        self.path_var = tk.StringVar()
        self.filter_var = tk.StringVar()
        self.status_var = tk.StringVar(value="就緒。按 F1 查看快捷鍵。")
        self.file_var = tk.StringVar(value="(未開啟 Excel)")
        self.img_info_var = tk.StringVar(value="")
        self.zoom_var = tk.StringVar(value="")
        self.row_var = tk.StringVar(value="—")
        self.far_val_var = tk.StringVar(value="")
        self.near_val_var = tk.StringVar(value="")
        self.cur_name_var = tk.StringVar(value="—")
        self.next_name_var = tk.StringVar(value="—")

    # ------------------------------------------------------------------ UI
    def _build_ui(self):
        style = ttk.Style()
        style.configure("Big.TLabel", font=("", 16, "bold"))
        style.configure("Name.TLabel", font=("", 13, "bold"), foreground="#0b57d0")
        style.configure("Accent.TButton", font=("", 11, "bold"), padding=6)
        style.configure("Treeview", rowheight=24)

        self._build_toolbar()

        main = ttk.PanedWindow(self.root, orient="horizontal")
        main.pack(fill="both", expand=True, padx=4, pady=(0, 2))

        left = ttk.Frame(main, width=270)
        self._build_browser(left)
        main.add(left, weight=0)

        center = ttk.PanedWindow(main, orient="vertical")
        main.add(center, weight=1)

        viewer_frame = ttk.Frame(center)
        info = ttk.Frame(viewer_frame)
        info.pack(fill="x")
        for txt, cmd in (("下一張 ▶", self.next_image), ("◀ 上一張", self.prev_image),
                         ("＋", lambda: self.viewer.zoom_by(1.25)), ("－", lambda: self.viewer.zoom_by(1 / 1.25)),
                         ("100%", lambda: self.viewer.toggle_actual()), ("符合視窗", lambda: self.viewer.fit())):
            ttk.Button(info, text=txt, command=cmd, width=len(txt) + 2, takefocus=0).pack(side="right", padx=1)
        ttk.Label(info, textvariable=self.zoom_var, width=7, anchor="e").pack(side="right", padx=4)
        ttk.Label(info, textvariable=self.img_info_var, style="Name.TLabel").pack(side="left", padx=4)
        self.viewer = ImageViewer(viewer_frame, on_zoom_change=self._on_zoom)
        self.viewer.pack(fill="both", expand=True)
        center.add(viewer_frame, weight=3)

        table_frame = ttk.Frame(center)
        self._build_table(table_frame)
        center.add(table_frame, weight=2)

        right = ttk.Frame(main, width=320)
        self._build_ops(right)
        main.add(right, weight=0)
        self.main_pane, self.center_pane = main, center

        status = ttk.Frame(self.root)
        status.pack(fill="x", side="bottom")
        self.status_label = ttk.Label(status, textvariable=self.status_var, anchor="w")
        self.status_label.pack(side="left", fill="x", expand=True, padx=6, pady=2)
        self.dirty_label = ttk.Label(status, text="", foreground="#c5221f")
        self.dirty_label.pack(side="right", padx=6)

    def _build_toolbar(self):
        bar = ttk.Frame(self.root, padding=(4, 4))
        bar.pack(fill="x")
        ttk.Button(bar, text="開啟 Excel (Ctrl+O)", command=self.open_excel).pack(side="left")
        ttk.Button(bar, text="儲存 (Ctrl+S)", command=self.save_excel).pack(side="left", padx=(4, 8))
        ttk.Label(bar, textvariable=self.file_var, width=26, foreground="#444").pack(side="left")

        def lab(t):
            ttk.Label(bar, text=t).pack(side="left", padx=(10, 2))

        lab("工作表")
        self.sheet_combo = ttk.Combobox(bar, textvariable=self.sheet_var, state="readonly", width=14)
        self.sheet_combo.pack(side="left")
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda e: self.load_sheet())
        lab("標題列")
        ttk.Spinbox(bar, from_=1, to=50, textvariable=self.header_var, width=4).pack(side="left")
        lab("遠照欄")
        ttk.Entry(bar, textvariable=self.far_var, width=4).pack(side="left")
        lab("近照欄")
        ttk.Entry(bar, textvariable=self.near_var, width=4).pack(side="left")
        lab("連號差")
        ttk.Spinbox(bar, from_=-20, to=20, textvariable=self.offset_var, width=4).pack(side="left")
        lab("顯示欄位")
        e = ttk.Entry(bar, textvariable=self.show_cols_var, width=14)
        e.pack(side="left")
        ttk.Button(bar, text="套用設定", command=self.apply_settings).pack(side="left", padx=6)
        ttk.Button(bar, text="快捷鍵 (F1)", command=self.show_help).pack(side="right")
        for w in bar.winfo_children():
            if isinstance(w, (ttk.Entry, ttk.Spinbox)) and w is not self.sheet_combo:
                w.bind("<Return>", lambda ev: (self.apply_settings(), self.tree.focus_set()))

    def _build_browser(self, parent):
        top = ttk.Frame(parent)
        top.pack(fill="x", pady=(0, 2))
        ttk.Button(top, text="⬆ 上一層", width=8, command=self.go_up, takefocus=0).pack(side="left")
        ttk.Button(top, text="選擇資料夾", command=self.choose_folder, takefocus=0).pack(side="left", padx=2)
        ttk.Button(top, text="⟳", width=3, command=self.refresh_folder, takefocus=0).pack(side="left")
        pe = ttk.Entry(parent, textvariable=self.path_var)
        pe.pack(fill="x", pady=2)
        pe.bind("<Return>", lambda e: self.open_folder(self.path_var.get().strip().strip('"')))

        fl = ttk.Frame(parent)
        fl.pack(fill="x", pady=2)
        ttk.Label(fl, text="篩選").pack(side="left")
        self.filter_entry = ttk.Entry(fl, textvariable=self.filter_var)
        self.filter_entry.pack(side="left", fill="x", expand=True, padx=(4, 0))
        self.filter_var.trace_add("write", lambda *a: self.refresh_folder(keep=True))
        self.filter_entry.bind("<Return>", lambda e: self._focus_list())
        self.filter_entry.bind("<Down>", lambda e: self._focus_list())

        box = ttk.Frame(parent)
        box.pack(fill="both", expand=True)
        self.listbox = tk.Listbox(box, activestyle="dotbox", exportselection=False, font=("", 11),
                                  selectbackground="#0b57d0", selectforeground="white")
        sb = ttk.Scrollbar(box, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.listbox.bind("<<ListboxSelect>>", self._on_list_select)
        self.listbox.bind("<Double-Button-1>", self._on_list_activate)
        self.listbox.bind("<Return>", self._on_list_activate)
        self.count_label = ttk.Label(parent, text="", foreground="#555")
        self.count_label.pack(fill="x")
        ttk.Label(parent, text="綠色 = 已填入 Excel 的照片", foreground=COLOR_USED_FILE).pack(fill="x")

    def _build_table(self, parent):
        self.tree = ttk.Treeview(parent, show="headings", selectmode="browse")
        vs = ttk.Scrollbar(parent, orient="vertical", command=self.tree.yview)
        hs = ttk.Scrollbar(parent, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        parent.rowconfigure(0, weight=1)
        parent.columnconfigure(0, weight=1)
        self.tree.tag_configure("both", background=COLOR_DONE_BOTH)
        self.tree.tag_configure("far", background=COLOR_DONE_FAR)
        self.tree.bind("<<TreeviewSelect>>", self._on_row_select)

    def _build_ops(self, parent):
        pad = {"padx": 6, "pady": 2}
        head = ttk.Frame(parent)
        head.pack(fill="x", **pad)
        ttk.Label(head, text="目前列：").pack(side="left")
        ttk.Label(head, textvariable=self.row_var, style="Big.TLabel").pack(side="left")

        vals = ttk.LabelFrame(parent, text="本列已填")
        vals.pack(fill="x", **pad)
        self.far_title = ttk.Label(vals, text="遠照 (I)")
        self.far_title.grid(row=0, column=0, sticky="w", padx=4)
        ttk.Label(vals, textvariable=self.far_val_var, style="Name.TLabel").grid(row=0, column=1, sticky="w")
        self.near_title = ttk.Label(vals, text="近照 (J)")
        self.near_title.grid(row=1, column=0, sticky="w", padx=4)
        ttk.Label(vals, textvariable=self.near_val_var, style="Name.TLabel").grid(row=1, column=1, sticky="w")

        cur = ttk.LabelFrame(parent, text="將填入")
        cur.pack(fill="x", **pad)
        ttk.Label(cur, text="目前照片").grid(row=0, column=0, sticky="w", padx=4)
        ttk.Label(cur, textvariable=self.cur_name_var, style="Name.TLabel").grid(row=0, column=1, sticky="w")
        ttk.Label(cur, text="連號照片").grid(row=1, column=0, sticky="w", padx=4)
        self.next_name_label = ttk.Label(cur, textvariable=self.next_name_var, font=("", 11, "bold"))
        self.next_name_label.grid(row=1, column=1, sticky="w")

        detail = ttk.LabelFrame(parent, text="本列內容 (缺失敘述)")
        detail.pack(fill="both", expand=True, **pad)
        self.detail = tk.Text(detail, height=8, wrap="word", font=("", 11), relief="flat",
                              background="#fafafa", takefocus=0)
        self.detail.pack(fill="both", expand=True)
        self.detail.tag_configure("key", foreground="#5f6368")
        self.detail.tag_configure("lock", foreground="#0b57d0", font=("", 11, "bold"))
        self.detail.configure(state="disabled")

        act = ttk.LabelFrame(parent, text="填入動作")
        act.pack(fill="x", **pad)
        act.columnconfigure(0, weight=1)
        act.columnconfigure(1, weight=1)
        ttk.Button(act, text="缺失：遠照 + 連號近照  [Space]", style="Accent.TButton",
                   command=self.act_defect, takefocus=0).grid(row=0, column=0, columnspan=2, sticky="ew", pady=2)
        ttk.Button(act, text="良好 / 無法檢測：只填遠照  [G]", style="Accent.TButton",
                   command=self.act_good, takefocus=0).grid(row=1, column=0, columnspan=2, sticky="ew", pady=2)
        btns = [
            ("填入遠照 [F]", self.act_far), ("填入近照 [N]", self.act_near),
            ("連號→近照 [L]", self.act_seq), ("清除本列 [Del]", self.act_clear),
            ("◀ 上一列 [W]", self.prev_row), ("下一列 [S] ▶", self.next_row),
            ("下一個未填 [U]", self.next_empty_row), ("復原 [Ctrl+Z]", self.undo),
        ]
        for i, (t, cmd) in enumerate(btns):
            ttk.Button(act, text=t, command=cmd, takefocus=0).grid(row=2 + i // 2, column=i % 2, sticky="ew", padx=1, pady=1)

        opt = ttk.LabelFrame(parent, text="選項")
        opt.pack(fill="x", **pad)
        for t, v in (("填入後自動跳下一列", self.auto_next_row),
                     ("填入後自動跳下一張照片 (缺失會跳過近照)", self.auto_next_img),
                     ("第一次儲存前先備份原檔", self.backup_var),
                     ("每次填入後自動存檔", self.autosave_var)):
            ttk.Checkbutton(opt, text=t, variable=v, takefocus=0).pack(anchor="w")

    def _place_sashes(self):
        """設定初始分隔線位置：左 280px、右 340px、看圖區佔中間上方 60%。"""
        self.root.update_idletasks()
        w = self.main_pane.winfo_width()
        h = self.center_pane.winfo_height()
        if w < 900 or h < 200:
            self.root.after(50, self._place_sashes)
            return
        self.main_pane.sashpos(0, self.cfg.get("left_w", 280))
        self.main_pane.sashpos(1, w - self.cfg.get("right_w", 340))
        self.center_pane.sashpos(0, int(h * self.cfg.get("view_ratio", 0.6)))

    # ------------------------------------------------------------------ keys
    def _bind_keys(self):
        def guard(func):
            def handler(event):
                if is_text_input(event.widget):
                    return None
                func()
                return "break"
            return handler

        keymap = {
            ("<Left>", "<a>", "<A>"): self.prev_image,
            ("<Right>", "<d>", "<D>"): self.next_image,
            ("<Home>",): lambda: self.show_image(0),
            ("<End>",): lambda: self.show_image(len(self.images) - 1),
            ("<BackSpace>", "<Alt-Up>"): self.go_up,
            ("<space>",): self.act_defect,
            ("<g>", "<G>"): self.act_good,
            ("<f>", "<F>"): self.act_far,
            ("<n>", "<N>"): self.act_near,
            ("<l>", "<L>"): self.act_seq,
            ("<Delete>",): self.act_clear,
            ("<w>", "<W>"): self.prev_row,
            ("<s>", "<S>"): self.next_row,
            ("<u>", "<U>"): self.next_empty_row,
            ("<plus>", "<equal>", "<KP_Add>"): lambda: self.viewer.zoom_by(1.25),
            ("<minus>", "<KP_Subtract>"): lambda: self.viewer.zoom_by(1 / 1.25),
            ("<Key-0>", "<KP_0>"): lambda: self.viewer.fit(),
        }
        for seqs, func in keymap.items():
            h = guard(func)
            for seq in seqs:
                self.root.bind_all(seq, h)
                # 清單/表格的預設按鍵行為會搶先處理，這裡直接覆蓋
                if seq not in ("<Up>", "<Down>"):
                    self.listbox.bind(seq, h)
                    self.tree.bind(seq, h)

        # 不受輸入框影響的組合鍵
        for seq, func in (("<Control-o>", self.open_excel), ("<Control-O>", self.open_excel),
                          ("<Control-s>", self.save_excel), ("<Control-S>", self.save_excel),
                          ("<Control-z>", self.undo), ("<Control-Z>", self.undo),
                          ("<Control-f>", self._focus_filter), ("<Control-F>", self._focus_filter),
                          ("<F5>", lambda: self.refresh_folder(keep=True)), ("<F1>", self.show_help)):
            self.root.bind_all(seq, lambda e, f=func: (f(), "break")[1])
        self.root.bind_all("<Escape>", lambda e: self._focus_list())

    def _focus_list(self):
        self.listbox.focus_set()
        return "break"

    def _focus_filter(self):
        self.filter_entry.focus_set()
        self.filter_entry.select_range(0, "end")

    # ------------------------------------------------------------------ 資料夾瀏覽
    def _restore_session(self):
        folder = self.cfg.get("folder")
        self.open_folder(folder if folder and os.path.isdir(folder) else os.path.expanduser("~"))
        xl = self.cfg.get("excel")
        if xl and os.path.isfile(xl):
            self.open_excel(xl, sheet=self.cfg.get("sheet"))
        self.listbox.focus_set()

    def choose_folder(self):
        d = filedialog.askdirectory(initialdir=self.cwd or os.path.expanduser("~"), title="選擇照片資料夾")
        if d:
            self.open_folder(d)

    def open_folder(self, path, select_name=None):
        if path != "" and not os.path.isdir(path):
            self.set_status(f"找不到資料夾：{path}", error=True)
            return
        if path != self.cwd:
            self.filter_var.set("")
        self.cwd = os.path.abspath(path) if path else ""
        self.path_var.set(self.cwd if self.cwd else "此電腦")
        self.refresh_folder(select_name=select_name)

    def refresh_folder(self, keep=False, select_name=None):
        if self.cwd is None:
            return
        prev_img = self.images[self.image_index] if keep and 0 <= self.image_index < len(self.images) else None
        dirs, imgs = [], []
        if self.cwd == "":
            dirs = list_drives()
        else:
            try:
                with os.scandir(self.cwd) as it:
                    for e in it:
                        if e.name.startswith((".", "~$")):
                            continue
                        try:
                            if e.is_dir():
                                dirs.append(e.path)
                            elif os.path.splitext(e.name)[1].lower() in IMAGE_EXTS:
                                imgs.append(e.path)
                        except OSError:
                            pass
            except OSError as exc:
                self.set_status(f"無法讀取資料夾：{exc}", error=True)
                return
        flt = self.filter_var.get().strip().lower()
        if flt:
            dirs = [d for d in dirs if flt in os.path.basename(d).lower()]
            imgs = [p for p in imgs if flt in os.path.basename(p).lower()]
        dirs.sort(key=lambda p: natural_key(os.path.basename(p)))
        imgs.sort(key=lambda p: natural_key(os.path.basename(p)))

        self.listbox.delete(0, "end")
        self.entries = []
        if self.cwd != "":
            self.entries.append(("up", None))
            self.listbox.insert("end", "⬆  .. (上一層)")
            self.listbox.itemconfig("end", foreground="#5f6368")
        for d in dirs:
            self.entries.append(("dir", d))
            self.listbox.insert("end", "📁 " + (os.path.basename(d.rstrip("\\/")) or d))
        self.images = imgs
        self._img_offset = len(self.entries)
        for p in imgs:
            self.entries.append(("img", p))
            self.listbox.insert("end", "    " + os.path.basename(p))
        self._color_used_files()
        self.count_label.config(text=f"資料夾 {len(dirs)} 個，照片 {len(imgs)} 張")

        target = None
        if prev_img in imgs:
            target = self._img_offset + imgs.index(prev_img)
        elif select_name:
            for i, (k, p) in enumerate(self.entries):
                if p and os.path.normcase(os.path.abspath(p)) == os.path.normcase(os.path.abspath(select_name)):
                    target = i
                    break
        if target is None:
            target = self._img_offset if imgs else (1 if len(self.entries) > 1 else 0)
        self.image_index = -1
        if self.entries:
            self._select_list_index(target)
        else:
            self.viewer.clear("此資料夾沒有照片")
            self._update_image_info()

    def _select_list_index(self, i):
        if not (0 <= i < len(self.entries)):
            return
        self.listbox.selection_clear(0, "end")
        self.listbox.selection_set(i)
        self.listbox.activate(i)
        self.listbox.see(i)
        self._on_list_select()

    def _on_list_select(self, event=None):
        sel = self.listbox.curselection()
        if not sel:
            return
        kind, path = self.entries[sel[0]]
        if kind == "img":
            idx = sel[0] - self._img_offset
            if idx != self.image_index:
                self.image_index = idx
                self.viewer.load(path)
                if idx + 1 < len(self.images):
                    self.root.after(150, lambda p=self.images[idx + 1]: self.viewer.preload(p))
        elif not self.images:
            self.viewer.clear("此資料夾沒有照片\n按 Enter 進入資料夾，Backspace 回上一層")
        self._update_image_info()

    def _on_list_activate(self, event=None):
        sel = self.listbox.curselection()
        if not sel:
            return "break"
        kind, path = self.entries[sel[0]]
        if kind == "up":
            self.go_up()
        elif kind == "dir":
            self.open_folder(path)
        return "break"

    def go_up(self):
        if not self.cwd:
            return
        parent = os.path.dirname(self.cwd)
        if parent == self.cwd:  # 已在磁碟根目錄
            if IS_WIN:
                self.open_folder("", select_name=self.cwd)
            return
        self.open_folder(parent, select_name=self.cwd)

    def show_image(self, idx):
        if not self.images:
            return
        idx = max(0, min(idx, len(self.images) - 1))
        self._select_list_index(self._img_offset + idx)

    def next_image(self, step=1):
        if self.images:
            self.show_image((self.image_index if self.image_index >= 0 else -1) + step)

    def prev_image(self):
        if self.images:
            self.show_image(max(self.image_index, 0) - 1)

    def current_image_name(self):
        if 0 <= self.image_index < len(self.images):
            return os.path.splitext(os.path.basename(self.images[self.image_index]))[0]
        return None

    def find_image(self, stem):
        for i, p in enumerate(self.images):
            if os.path.splitext(os.path.basename(p))[0] == stem:
                return i
        return -1

    def _on_zoom(self, scale, is_fit):
        self.zoom_var.set(f"{scale * 100:.0f}%")

    def _update_image_info(self):
        name = self.current_image_name()
        if name is None:
            self.img_info_var.set("")
            self.cur_name_var.set("—")
            self.next_name_var.set("—")
            return
        fname = os.path.basename(self.images[self.image_index])
        extra = ""
        if name in self.used:
            extra = "   ✔ 已使用：" + "、".join(self.used[name])
        self.img_info_var.set(f"{fname}   ({self.image_index + 1}/{len(self.images)}){extra}")
        self.cur_name_var.set(name)
        nxt = shift_number(name, self.offset())
        if nxt is None:
            self.next_name_var.set("(檔名無數字)")
            self.next_name_label.config(foreground="#c5221f")
        elif self.find_image(nxt) >= 0:
            self.next_name_var.set(nxt)
            self.next_name_label.config(foreground="#1a7f37")
        else:
            self.next_name_var.set(nxt + "  (資料夾中找不到)")
            self.next_name_label.config(foreground="#e37400")

    def _color_used_files(self):
        if not self.entries:
            return
        for i, (kind, path) in enumerate(self.entries):
            if kind != "img":
                continue
            stem = os.path.splitext(os.path.basename(path))[0]
            self.listbox.itemconfig(i, foreground=COLOR_USED_FILE if stem in self.used else "black")

    # ------------------------------------------------------------------ Excel
    def open_excel(self, path=None, sheet=None):
        if not self._confirm_discard():
            return
        if not path:
            path = filedialog.askopenfilename(
                title="開啟 Excel", initialdir=os.path.dirname(self.model.path or "") or self.cwd or None,
                filetypes=[("Excel 活頁簿", "*.xlsx *.xlsm"), ("所有檔案", "*.*")])
            if not path:
                return
        try:
            self.model.load(path)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"無法開啟 Excel：\n{exc}")
            return
        self.backup_done = False
        self.undo_stack.clear()
        self.file_var.set(os.path.basename(path))
        self.sheet_combo["values"] = self.model.sheet_names
        if sheet not in self.model.sheet_names:
            sheet = self.model.sheet_names[0]
        self.sheet_var.set(sheet)
        self.load_sheet()
        self.set_status(f"已開啟 {path}")

    def load_sheet(self):
        if not self.model.loaded:
            return
        try:
            self.model.select_sheet(self.sheet_var.get())
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"無法讀取工作表：\n{exc}")
            return
        self.apply_settings()

    def far_col(self):
        return column_index_from_string(self.far_var.get().strip().upper())

    def near_col(self):
        return column_index_from_string(self.near_var.get().strip().upper())

    def offset(self):
        try:
            return int(self.offset_var.get())
        except (tk.TclError, ValueError):
            return 1

    def apply_settings(self):
        try:
            far, near = self.far_col(), self.near_col()
            show = parse_columns(self.show_cols_var.get())
            hdr = int(self.header_var.get())
        except Exception:
            messagebox.showerror(APP_TITLE, "欄位設定格式錯誤。\n遠照/近照請填欄位字母 (例: I、J)；\n顯示欄位例：A:F,I,J (空白=全部)")
            return
        self.far_title.config(text=f"遠照 ({get_column_letter(far)})")
        self.near_title.config(text=f"近照 ({get_column_letter(near)})")
        self._update_image_info()
        if not self.model.loaded:
            return
        self.model.header_row = max(1, hdr)
        self.model.ensure_size(self.model.header_row, max(far, near))
        if show is None:
            show = list(range(1, self.model.max_col + 1))
        # 遠照/近照欄固定顯示在最左側 (列號之後)，不必捲動就看得到
        self.show_cols = [far, near] + [c for c in show if c not in (far, near)]
        self._rebuild_table()

    def _rebuild_table(self):
        keep = self.current_row
        tree = self.tree
        tree.delete(*tree.get_children())
        cols = ["_row"] + [f"c{c}" for c in self.show_cols]
        tree.configure(columns=cols)
        far, near = self.far_col(), self.near_col()
        tree.heading("_row", text="列")
        tree.column("_row", width=48, minwidth=40, stretch=False, anchor="e")
        for c in self.show_cols:
            letter = get_column_letter(c)
            title = self.model.header(c)
            if c in (far, near):
                kind = "遠照" if c == far else "近照"
                head = f"★{letter} {kind}" + ("" if title in ("", kind) else f" {title}")
                width = 130
            else:
                head, width = f"{letter} {title}", min(max(70, len(title) * 16 + 30), 260)
            tree.heading(f"c{c}", text=head)
            tree.column(f"c{c}", width=width, minwidth=40, stretch=False)
        for r in self.model.data_rows():
            tree.insert("", "end", iid=str(r), values=self._row_values(r), tags=self._row_tags(r))
        self._rebuild_used()
        children = tree.get_children()
        if children:
            target = str(keep) if keep and tree.exists(str(keep)) else children[0]
            self.select_row(int(target))
        else:
            self.current_row = None
            self._update_row_panel()

    def _row_values(self, r):
        vals = [r]
        for c in self.show_cols:
            vals.append(cell_text(self.model.get(r, c)).replace("\n", " ⏎ "))
        return vals

    def _row_tags(self, r):
        far = cell_text(self.model.get(r, self.far_col())).strip()
        near = cell_text(self.model.get(r, self.near_col())).strip()
        if far and near:
            return ("both",)
        if far or near:
            return ("far",)
        return ()

    def _refresh_row(self, r):
        iid = str(r)
        if self.tree.exists(iid):
            self.tree.item(iid, values=self._row_values(r), tags=self._row_tags(r))

    def _rebuild_used(self):
        self.used = {}
        if self.model.loaded:
            for r in self.model.data_rows():
                for c, label in ((self.far_col(), "遠"), (self.near_col(), "近")):
                    v = cell_text(self.model.get(r, c)).strip()
                    if v:
                        self.used.setdefault(v, []).append(f"第{r}列{label}")
        self._color_used_files()
        self._update_image_info()

    def _on_row_select(self, event=None):
        sel = self.tree.selection()
        if sel:
            self.current_row = int(sel[0])
            self._update_row_panel()

    def select_row(self, r):
        iid = str(r)
        if not self.tree.exists(iid):
            return
        self.tree.selection_set(iid)
        self.tree.focus(iid)
        self.tree.see(iid)
        self.current_row = r
        self._update_row_panel()

    def _update_row_panel(self):
        r = self.current_row
        d = self.detail
        d.configure(state="normal")
        d.delete("1.0", "end")
        if r is None or not self.model.loaded:
            self.row_var.set("—")
            self.far_val_var.set("")
            self.near_val_var.set("")
        else:
            self.row_var.set(f"第 {r} 列")
            far, near = self.far_col(), self.near_col()
            self.far_val_var.set(cell_text(self.model.get(r, far)) or "(空)")
            self.near_val_var.set(cell_text(self.model.get(r, near)) or "(空)")
            for c in range(1, self.model.max_col + 1):
                v = cell_text(self.model.get(r, c))
                if not v and c not in (far, near):
                    continue
                key = f"{get_column_letter(c)} {self.model.header(c)}：".strip()
                d.insert("end", key, "key")
                d.insert("end", (v or "(空)") + "\n", "lock" if c in (far, near) else ())
        d.configure(state="disabled")

    def prev_row(self):
        if self.current_row is None:
            return
        prev = self.tree.prev(str(self.current_row))
        if prev:
            self.select_row(int(prev))

    def next_row(self):
        if self.current_row is None:
            return
        nxt = self.tree.next(str(self.current_row))
        if nxt:
            self.select_row(int(nxt))

    def next_empty_row(self):
        if not self.model.loaded:
            return
        far = self.far_col()
        start = self.current_row or 0
        rows = list(self.model.data_rows())
        for r in rows:
            if r > start and not cell_text(self.model.get(r, far)).strip():
                self.select_row(r)
                return
        for r in rows:  # 從頭再找一次
            if not cell_text(self.model.get(r, far)).strip():
                self.select_row(r)
                self.set_status("已從頭開始搜尋未填列")
                return
        self.set_status("所有列的遠照欄都已填寫 🎉")

    # ------------------------------------------------------------------ 填入動作
    def _can_write(self, need_image=True):
        if not self.model.loaded:
            self.set_status("請先開啟 Excel (Ctrl+O)", error=True)
            return False
        if self.current_row is None:
            self.set_status("請先在表格中選擇要填寫的列", error=True)
            return False
        if need_image and self.current_image_name() is None:
            self.set_status("請先選擇一張照片", error=True)
            return False
        return True

    def _write(self, changes, msg, advance_row=False, image_step=0):
        """changes: [(row, col, value)]，作為一個可復原的動作。"""
        group = []
        try:
            for r, c, v in changes:
                old = self.model.get(r, c)
                self.model.set(r, c, v)
                group.append((r, c, old))
        except ValueError as exc:
            for r, c, old in reversed(group):
                self.model.set(r, c, old)
            messagebox.showerror(APP_TITLE, str(exc))
            return
        self.undo_stack.append(group)
        del self.undo_stack[:-200]
        for r in {r for r, _, _ in changes}:
            self._refresh_row(r)
        self._rebuild_used()
        self._update_row_panel()
        self._update_dirty()
        self.set_status(msg)
        if self.autosave_var.get():
            self.save_excel(quiet=True)
        if advance_row and self.auto_next_row.get():
            self.next_row()
        if image_step and self.auto_next_img.get():
            self.show_image(self.image_index + image_step)

    def act_defect(self):
        """缺失：遠照 = 目前照片，近照 = 連號照片。"""
        if not self._can_write():
            return
        name = self.current_image_name()
        nxt = shift_number(name, self.offset())
        if nxt is None:
            self.set_status("檔名沒有數字，無法產生連號；請改用 F / N 分別填入", error=True)
            return
        r = self.current_row
        idx = self.find_image(nxt)
        warn = "" if idx >= 0 else "  ⚠ 資料夾中找不到近照檔案，請確認"
        # 跳到近照的下一張 (若近照在後面)，否則跳下一張
        step = (idx - self.image_index + 1) if idx > self.image_index else 1
        self._write([(r, self.far_col(), name), (r, self.near_col(), nxt)],
                    f"第 {r} 列 缺失 → 遠照 {name}，近照 {nxt}{warn}", advance_row=True, image_step=step)
        if warn:
            self.status_label.config(foreground="#e37400")

    def act_good(self):
        """良好 / 無法檢測：只填遠照，並清除近照。"""
        if not self._can_write():
            return
        name, r = self.current_image_name(), self.current_row
        changes = [(r, self.far_col(), name)]
        if self.model.get(r, self.near_col()) not in (None, ""):
            changes.append((r, self.near_col(), None))
        self._write(changes, f"第 {r} 列 良好/無法檢測 → 遠照 {name}", advance_row=True, image_step=1)

    def act_far(self):
        if self._can_write():
            name, r = self.current_image_name(), self.current_row
            self._write([(r, self.far_col(), name)], f"第 {r} 列 遠照 ← {name}")

    def act_near(self):
        if self._can_write():
            name, r = self.current_image_name(), self.current_row
            self._write([(r, self.near_col(), name)], f"第 {r} 列 近照 ← {name}")

    def act_seq(self):
        """連號：依本列遠照值 (若空則用目前照片) ± 連號差 填入近照。"""
        if not self._can_write(need_image=False):
            return
        r = self.current_row
        base = cell_text(self.model.get(r, self.far_col())).strip() or self.current_image_name()
        nxt = shift_number(base, self.offset())
        if nxt is None:
            self.set_status("遠照值沒有數字，無法產生連號", error=True)
            return
        warn = "" if self.find_image(nxt) >= 0 else "  ⚠ 資料夾中找不到此檔案"
        self._write([(r, self.near_col(), nxt)], f"第 {r} 列 近照 ← 連號 {nxt}{warn}")
        if warn:
            self.status_label.config(foreground="#e37400")

    def act_clear(self):
        if not self._can_write(need_image=False):
            return
        r = self.current_row
        self._write([(r, self.far_col(), None), (r, self.near_col(), None)], f"第 {r} 列 已清除遠照/近照")

    def undo(self):
        if not self.undo_stack:
            self.set_status("沒有可復原的動作")
            return
        group = self.undo_stack.pop()
        for r, c, old in reversed(group):
            self.model.set(r, c, old)
            self._refresh_row(r)
        self._rebuild_used()
        self.select_row(group[0][0])
        self._update_dirty()
        self.set_status(f"已復原第 {group[0][0]} 列")

    # ------------------------------------------------------------------ 儲存
    def save_excel(self, quiet=False):
        if not self.model.loaded:
            self.set_status("尚未開啟 Excel", error=True)
            return False
        try:
            self.model.save(backup=self.backup_var.get() and not self.backup_done)
            self.backup_done = True
        except PermissionError:
            messagebox.showerror(APP_TITLE, "無法寫入檔案！\n檔案可能正在 Excel 中開啟，請先關閉 Excel 後再儲存。")
            return False
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"儲存失敗：\n{exc}")
            return False
        self._update_dirty()
        if not quiet:
            self.set_status(f"已儲存 {self.model.path}  ({datetime.datetime.now():%H:%M:%S})")
        return True

    def _update_dirty(self):
        self.dirty_label.config(text="● 尚未儲存" if self.model.dirty else "")
        self.root.title(("* " if self.model.dirty else "") + APP_TITLE +
                        (f" - {os.path.basename(self.model.path)}" if self.model.path else ""))

    def _confirm_discard(self):
        if not self.model.dirty:
            return True
        ans = messagebox.askyesnocancel(APP_TITLE, "Excel 有尚未儲存的變更，要先儲存嗎？")
        if ans is None:
            return False
        if ans:
            return self.save_excel()
        return True

    def on_close(self):
        if not self._confirm_discard():
            return
        self._save_config()
        self.root.destroy()

    # ------------------------------------------------------------------ 其他
    def set_status(self, msg, error=False):
        self.status_var.set(msg)
        self.status_label.config(foreground="#c5221f" if error else "black")

    def show_help(self):
        win = tk.Toplevel(self.root)
        win.title("快捷鍵說明")
        win.transient(self.root)
        frm = ttk.Frame(win, padding=12)
        frm.pack(fill="both", expand=True)
        for i, (k, v) in enumerate(SHORTCUTS):
            if not v:
                ttk.Label(frm, text=k, font=("", 11, "bold"), foreground="#0b57d0").grid(
                    row=i, column=0, columnspan=2, sticky="w", pady=(8, 2))
            else:
                ttk.Label(frm, text=k, font=("Consolas", 11)).grid(row=i, column=0, sticky="w", padx=(12, 16))
                ttk.Label(frm, text=v).grid(row=i, column=1, sticky="w")
        ttk.Label(frm, text="※ 游標在輸入框中時，單鍵快捷鍵不作用；按 Esc 回到檔案清單。",
                  foreground="#5f6368").grid(row=len(SHORTCUTS), column=0, columnspan=2, sticky="w", pady=(10, 0))
        ttk.Button(frm, text="關閉", command=win.destroy).grid(row=len(SHORTCUTS) + 1, column=1, sticky="e", pady=8)
        win.bind("<Escape>", lambda e: win.destroy())
        win.focus_set()


def main():
    if IS_WIN:
        try:  # 高 DPI 螢幕不模糊 (需在建立視窗前呼叫)
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
