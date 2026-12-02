# -*- coding: utf-8 -*-
"""主視窗：組合各元件，並負責「填入 / 復原 / 儲存」等流程。"""
import datetime
import os

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from . import keybindings
from .config import APP_TITLE, COLOR_ACCENT, COLOR_ERROR, COLOR_WARN, Config
from .excel_model import ExcelModel
from .excel_table import ExcelTable
from .file_browser import FileBrowser
from .help_dialog import show_help
from .image_viewer import ImageViewer
from .ops_panel import OpsPanel
from .toolbar import Toolbar
from .utils import col_index, parse_columns, shift_number


class App:
    def __init__(self, root, config=None):
        self.root = root
        self.cfg = config or Config()
        self.model = ExcelModel()
        self.undo_stack = []
        self.used = {}
        self.backup_done = False
        self.far, self.near = col_index(self.cfg["far_col"]), col_index(self.cfg["near_col"])

        root.title(APP_TITLE)
        root.geometry(self.cfg["geometry"])
        root.minsize(1000, 600)
        self.status_var = tk.StringVar(value="就緒。按 F1 查看快捷鍵。")
        self.img_info_var = tk.StringVar()
        self.zoom_var = tk.StringVar()
        self.opts = {k: tk.BooleanVar(value=self.cfg[k])
                     for k in ("auto_next_row", "auto_next_img", "backup", "autosave")}

        self._build_ui()
        keybindings.bind_all(self)
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.after(50, self._place_sashes)
        root.after(100, self._restore_session)

    # ================================================================ 介面
    def _build_ui(self):
        style = ttk.Style()
        style.configure("Big.TLabel", font=("", 16, "bold"))
        style.configure("Name.TLabel", font=("", 13, "bold"), foreground=COLOR_ACCENT)
        style.configure("Accent.TButton", font=("", 11, "bold"), padding=6)
        style.configure("Treeview", rowheight=24)

        self.toolbar = Toolbar(self.root, self.cfg, {
            "open": self.open_excel, "save": self.save_excel, "apply": self.apply_settings,
            "sheet": self.load_sheet, "help": self.show_help})
        self.toolbar.pack(fill="x")

        status = ttk.Frame(self.root)
        status.pack(fill="x", side="bottom")
        self.status_label = ttk.Label(status, textvariable=self.status_var, anchor="w")
        self.status_label.pack(side="left", fill="x", expand=True, padx=6, pady=2)
        self.dirty_label = ttk.Label(status, text="", foreground=COLOR_ERROR)
        self.dirty_label.pack(side="right", padx=6)

        self.main_pane = ttk.PanedWindow(self.root, orient="horizontal")
        self.main_pane.pack(fill="both", expand=True, padx=4, pady=(0, 2))

        # 左：檔案瀏覽
        self.browser = FileBrowser(self.main_pane, on_image_change=self._on_image_change,
                                   on_status=self.set_status)
        self.main_pane.add(self.browser, weight=0)

        # 中：看圖 + 表格
        self.center_pane = ttk.PanedWindow(self.main_pane, orient="vertical")
        self.main_pane.add(self.center_pane, weight=1)
        viewer_frame = ttk.Frame(self.center_pane)
        self._build_viewer_bar(viewer_frame)
        self.viewer = ImageViewer(viewer_frame, on_zoom_change=lambda s, fit: self.zoom_var.set(f"{s * 100:.0f}%"))
        self.viewer.pack(fill="both", expand=True)
        self.center_pane.add(viewer_frame, weight=3)
        self.table = ExcelTable(self.center_pane, on_row_change=self._on_row_change)
        self.center_pane.add(self.table, weight=2)

        # 右：操作區
        o = self.opts
        self.ops = OpsPanel(self.main_pane, actions={
            "defect": self.act_defect, "good": self.act_good, "far": self.act_far, "near": self.act_near,
            "seq": self.act_seq, "clear": self.act_clear, "prev_row": self.table.prev,
            "next_row": self.table.next, "next_empty": self.next_empty_row, "undo": self.undo,
        }, options=[
            ("填入後自動跳下一列", o["auto_next_row"]),
            ("填入後自動跳下一張照片 (缺失會跳過近照)", o["auto_next_img"]),
            ("第一次儲存前先備份原檔", o["backup"]),
            ("每次填入後自動存檔", o["autosave"]),
        ])
        self.main_pane.add(self.ops, weight=0)
        self.ops.set_columns(self.far, self.near)

    def _build_viewer_bar(self, parent):
        bar = ttk.Frame(parent)
        bar.pack(fill="x")
        v = lambda: self.viewer  # noqa: E731  (viewer 在之後才建立)
        for text, cmd in (("下一張 ▶", lambda: self.browser.next()), ("◀ 上一張", lambda: self.browser.prev()),
                          ("＋", lambda: v().zoom_by(1.25)), ("－", lambda: v().zoom_by(1 / 1.25)),
                          ("100%", lambda: v().toggle_actual()), ("符合視窗", lambda: v().fit())):
            ttk.Button(bar, text=text, command=cmd, width=len(text) + 2, takefocus=0).pack(side="right", padx=1)
        ttk.Label(bar, textvariable=self.zoom_var, width=7, anchor="e").pack(side="right", padx=4)
        ttk.Label(bar, textvariable=self.img_info_var, style="Name.TLabel").pack(side="left", padx=4)

    def _place_sashes(self):
        """初始分隔線位置 (記憶上次大小)。"""
        self.root.update_idletasks()
        w, h = self.main_pane.winfo_width(), self.center_pane.winfo_height()
        if w < 900 or h < 200:
            self.root.after(50, self._place_sashes)
            return
        self.main_pane.sashpos(0, self.cfg["left_w"])
        self.main_pane.sashpos(1, w - self.cfg["right_w"])
        self.center_pane.sashpos(0, int(h * self.cfg["view_ratio"]))

    # ================================================================ 事件
    def _restore_session(self):
        folder = self.cfg["folder"]
        self.browser.open_folder(folder if folder and os.path.isdir(folder) else os.path.expanduser("~"))
        if self.cfg["excel"] and os.path.isfile(self.cfg["excel"]):
            self.open_excel(self.cfg["excel"], sheet=self.cfg["sheet"])
        self.browser.focus_list()

    def _on_image_change(self, path, message=None):
        if path:
            self.viewer.load(path)
            nxt = self.browser.neighbor_path(1)
            if nxt:
                self.root.after(150, lambda: self.viewer.preload(nxt))
        else:
            self.viewer.clear(message or "")
        self._update_image_info()

    def _on_row_change(self, row):
        self.ops.show_row(self.model, row, self.far, self.near)

    def _update_image_info(self):
        name = self.browser.current_name()
        if name is None:
            self.img_info_var.set("")
            self.ops.show_names(None, None, None)
            return
        b = self.browser
        extra = "   ✔ 已使用：" + "、".join(self.used[name]) if name in self.used else ""
        self.img_info_var.set(f"{os.path.basename(b.current_path())}   ({b.index + 1}/{len(b.images)}){extra}")
        nxt = shift_number(name, self.toolbar.offset())
        self.ops.show_names(name, nxt, None if nxt is None else b.find(nxt) >= 0)

    # ================================================================ Excel
    def open_excel(self, path=None, sheet=None):
        if not self._confirm_discard():
            return
        if not path:
            path = filedialog.askopenfilename(
                title="開啟 Excel",
                initialdir=os.path.dirname(self.model.path or "") or self.browser.cwd or None,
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
        self.toolbar.set_file(self.model.filename, self.model.sheet_names)
        if sheet not in self.model.sheet_names:
            sheet = self.model.sheet_names[0]
        self.toolbar.sheet_var.set(sheet)
        self.load_sheet()
        self._update_dirty()
        self.set_status(f"已開啟 {path}")

    def load_sheet(self):
        if not self.model.loaded:
            return
        try:
            self.model.select_sheet(self.toolbar.sheet_var.get())
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"無法讀取工作表：\n{exc}")
            return
        self.apply_settings()

    def apply_settings(self):
        t = self.toolbar.values()
        try:
            far, near = col_index(t["far_col"]), col_index(t["near_col"])
            show = parse_columns(t["show_cols"])
        except Exception:
            messagebox.showerror(APP_TITLE, "欄位設定格式錯誤。\n遠照/近照請填欄位字母 (例: I、J)；\n"
                                            "顯示欄位例：A:F,I,J (空白=全部)")
            return
        self.far, self.near = far, near
        self.ops.set_columns(far, near)
        if self.model.loaded:
            self.model.header_row = max(1, t["header_row"])
            self.model.ensure_size(self.model.header_row, max(far, near))
            self.table.build(self.model, show, far, near)
        self._rebuild_used()
        self.table.tree.focus_set()

    def _rebuild_used(self):
        self.used = self.model.used_names(self.far, self.near) if self.model.loaded else {}
        self.browser.set_used(self.used)
        self._update_image_info()

    def next_empty_row(self):
        result = self.table.next_empty()
        if result == "wrapped":
            self.set_status("已從頭開始搜尋未填列")
        elif result == "none" and self.model.loaded:
            self.set_status("所有列的遠照欄都已填寫 🎉")

    # ================================================================ 填入動作
    def _ready(self, need_image=True):
        if not self.model.loaded:
            self.set_status("請先開啟 Excel (Ctrl+O)", error=True)
        elif self.table.current_row is None:
            self.set_status("請先在表格中選擇要填寫的列", error=True)
        elif need_image and self.browser.current_name() is None:
            self.set_status("請先選擇一張照片", error=True)
        else:
            return True
        return False

    def _write(self, changes, msg, advance_row=False, image_step=0, warn=False):
        """changes: [(row, col, value)]，視為一個可復原的動作。"""
        try:
            group = self.model.apply(changes)
        except ValueError as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        self.undo_stack.append(group)
        del self.undo_stack[:-200]
        for r in {r for r, _, _ in changes}:
            self.table.refresh_row(r)
        self._rebuild_used()
        self._on_row_change(self.table.current_row)
        self._update_dirty()
        self.set_status(msg, warn=warn)
        if self.opts["autosave"].get():
            self.save_excel(quiet=True)
        if advance_row and self.opts["auto_next_row"].get():
            self.table.next()
        if image_step and self.opts["auto_next_img"].get():
            self.browser.show(self.browser.index + image_step)

    def act_defect(self):
        """缺失：遠照 = 目前照片，近照 = 連號照片。"""
        if not self._ready():
            return
        name = self.browser.current_name()
        nxt = shift_number(name, self.toolbar.offset())
        if nxt is None:
            self.set_status("檔名沒有數字，無法產生連號；請改用 F / N 分別填入", error=True)
            return
        r, idx = self.table.current_row, self.browser.find(nxt)
        cur = self.browser.index
        step = (idx - cur + 1) if idx > cur else 1  # 跳過近照
        warn = idx < 0
        self._write([(r, self.far, name), (r, self.near, nxt)],
                    f"第 {r} 列 缺失 → 遠照 {name}，近照 {nxt}" + ("  ⚠ 資料夾中找不到近照檔案，請確認" if warn else ""),
                    advance_row=True, image_step=step, warn=warn)

    def act_good(self):
        """良好 / 無法檢測：只填遠照，並清除近照。"""
        if not self._ready():
            return
        name, r = self.browser.current_name(), self.table.current_row
        changes = [(r, self.far, name)]
        if self.model.text(r, self.near):
            changes.append((r, self.near, None))
        self._write(changes, f"第 {r} 列 良好/無法檢測 → 遠照 {name}", advance_row=True, image_step=1)

    def act_far(self):
        if self._ready():
            name, r = self.browser.current_name(), self.table.current_row
            self._write([(r, self.far, name)], f"第 {r} 列 遠照 ← {name}")

    def act_near(self):
        if self._ready():
            name, r = self.browser.current_name(), self.table.current_row
            self._write([(r, self.near, name)], f"第 {r} 列 近照 ← {name}")

    def act_seq(self):
        """連號：依本列遠照值 (若空則用目前照片) ± 連號差 填入近照。"""
        if not self._ready(need_image=False):
            return
        r = self.table.current_row
        base = self.model.text(r, self.far) or self.browser.current_name()
        nxt = shift_number(base, self.toolbar.offset())
        if nxt is None:
            self.set_status("遠照值沒有數字，無法產生連號", error=True)
            return
        warn = self.browser.find(nxt) < 0
        self._write([(r, self.near, nxt)],
                    f"第 {r} 列 近照 ← 連號 {nxt}" + ("  ⚠ 資料夾中找不到此檔案" if warn else ""), warn=warn)

    def act_clear(self):
        if self._ready(need_image=False):
            r = self.table.current_row
            self._write([(r, self.far, None), (r, self.near, None)], f"第 {r} 列 已清除遠照/近照")

    def undo(self):
        if not self.undo_stack:
            self.set_status("沒有可復原的動作")
            return
        group = self.undo_stack.pop()
        self.model.apply([(r, c, old) for r, c, old in reversed(group)])
        for r, _, _ in group:
            self.table.refresh_row(r)
        self._rebuild_used()
        self.table.select(group[0][0])
        self._update_dirty()
        self.set_status(f"已復原第 {group[0][0]} 列")

    # ================================================================ 儲存 / 關閉
    def save_excel(self, quiet=False):
        if not self.model.loaded:
            self.set_status("尚未開啟 Excel", error=True)
            return False
        try:
            self.model.save(backup=self.opts["backup"].get() and not self.backup_done)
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
        dirty = self.model.dirty
        self.dirty_label.config(text="● 尚未儲存" if dirty else "")
        name = f" - {self.model.filename}" if self.model.path else ""
        self.root.title(("* " if dirty else "") + APP_TITLE + name)

    def _confirm_discard(self):
        if not self.model.dirty:
            return True
        ans = messagebox.askyesnocancel(APP_TITLE, "Excel 有尚未儲存的變更，要先儲存嗎？")
        if ans is None:
            return False
        return self.save_excel() if ans else True

    def _save_config(self):
        c = self.cfg
        try:
            w = self.main_pane.winfo_width()
            c["left_w"] = self.main_pane.sashpos(0)
            c["right_w"] = w - self.main_pane.sashpos(1)
            c["view_ratio"] = round(self.center_pane.sashpos(0) / max(self.center_pane.winfo_height(), 1), 3)
        except tk.TclError:
            pass
        c.update(self.toolbar.values())
        c.update({k: v.get() for k, v in self.opts.items()})
        c.update(geometry=self.root.geometry(), folder=self.browser.cwd or "", excel=self.model.path or "")
        c.save()

    def on_close(self):
        if self._confirm_discard():
            self._save_config()
            self.root.destroy()

    # ================================================================ 其他
    def set_status(self, msg, error=False, warn=False):
        self.status_var.set(msg)
        self.status_label.config(foreground=COLOR_ERROR if error else COLOR_WARN if warn else "black")

    def show_help(self):
        show_help(self.root)
