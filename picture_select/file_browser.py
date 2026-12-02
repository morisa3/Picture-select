# -*- coding: utf-8 -*-
"""檔案瀏覽元件：資料夾 / 圖片清單、上一層、路徑列、篩選。"""
import os

import tkinter as tk
from tkinter import filedialog, ttk

from .config import COLOR_USED_FILE, IMAGE_EXTS, IS_WIN
from .utils import list_drives, natural_key, stem


class FileBrowser(ttk.Frame):
    """
    on_image_change(path or None, message)  目前照片改變時呼叫
    on_status(message, error=False)           狀態列訊息
    """

    def __init__(self, master, on_image_change=None, on_status=None):
        super().__init__(master)
        self.on_image_change = on_image_change or (lambda p, m=None: None)
        self.on_status = on_status or (lambda m, error=False: None)
        self.cwd = None          # 目前資料夾；"" 代表磁碟清單 (Windows)
        self.entries = []        # 清單每一列 ("up"|"dir"|"img", path)
        self.images = []         # 目前資料夾所有圖片 (完整路徑)
        self.index = -1          # 目前圖片索引
        self._img_offset = 0
        self.used = set()
        self.path_var = tk.StringVar()
        self.filter_var = tk.StringVar()
        self._build()

    # -- UI ---------------------------------------------------------------
    def _build(self):
        top = ttk.Frame(self)
        top.pack(fill="x", pady=(0, 2))
        ttk.Button(top, text="⬆ 上一層", width=8, command=self.go_up, takefocus=0).pack(side="left")
        ttk.Button(top, text="選擇資料夾", command=self.choose_folder, takefocus=0).pack(side="left", padx=2)
        ttk.Button(top, text="⟳", width=3, command=lambda: self.refresh(keep=True), takefocus=0).pack(side="left")

        pe = ttk.Entry(self, textvariable=self.path_var)
        pe.pack(fill="x", pady=2)
        pe.bind("<Return>", lambda e: self.open_folder(self.path_var.get().strip().strip('"')))

        fl = ttk.Frame(self)
        fl.pack(fill="x", pady=2)
        ttk.Label(fl, text="篩選").pack(side="left")
        self.filter_entry = ttk.Entry(fl, textvariable=self.filter_var)
        self.filter_entry.pack(side="left", fill="x", expand=True, padx=(4, 0))
        self.filter_var.trace_add("write", lambda *a: self.refresh(keep=True))
        self.filter_entry.bind("<Return>", lambda e: self.focus_list())
        self.filter_entry.bind("<Down>", lambda e: self.focus_list())

        box = ttk.Frame(self)
        box.pack(fill="both", expand=True)
        self.listbox = tk.Listbox(box, activestyle="dotbox", exportselection=False, font=("", 11),
                                  selectbackground="#0b57d0", selectforeground="white")
        sb = ttk.Scrollbar(box, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.listbox.bind("<<ListboxSelect>>", self._on_select)
        self.listbox.bind("<Double-Button-1>", self._on_activate)
        self.listbox.bind("<Return>", self._on_activate)

        self.count_label = ttk.Label(self, text="", foreground="#555")
        self.count_label.pack(fill="x")
        ttk.Label(self, text="綠色 = 已填入 Excel 的照片", foreground=COLOR_USED_FILE).pack(fill="x")

    def focus_list(self):
        self.listbox.focus_set()
        return "break"

    def focus_filter(self):
        self.filter_entry.focus_set()
        self.filter_entry.select_range(0, "end")

    # -- 資料夾 -----------------------------------------------------------
    def choose_folder(self):
        d = filedialog.askdirectory(initialdir=self.cwd or os.path.expanduser("~"), title="選擇照片資料夾")
        if d:
            self.open_folder(d)

    def open_folder(self, path, select=None):
        if path != "" and not os.path.isdir(path):
            self.on_status(f"找不到資料夾：{path}", error=True)
            return
        new = os.path.abspath(path) if path else ""
        if new != self.cwd:
            self.cwd = new
            self.filter_var.set("")  # 會觸發 refresh
        self.path_var.set(self.cwd or "此電腦")
        self.refresh(select=select)

    def go_up(self):
        if not self.cwd:
            return
        parent = os.path.dirname(self.cwd)
        if parent == self.cwd:  # 已在磁碟根目錄
            if IS_WIN:
                self.open_folder("", select=self.cwd)
            return
        self.open_folder(parent, select=self.cwd)

    def _scan(self):
        if self.cwd == "":
            return list_drives(), []
        dirs, imgs = [], []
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
        return dirs, imgs

    def refresh(self, keep=False, select=None):
        if self.cwd is None:
            return
        prev = self.current_path() if keep else None
        try:
            dirs, imgs = self._scan()
        except OSError as exc:
            self.on_status(f"無法讀取資料夾：{exc}", error=True)
            return
        flt = self.filter_var.get().strip().lower()
        if flt:
            dirs = [d for d in dirs if flt in os.path.basename(d).lower()]
            imgs = [p for p in imgs if flt in os.path.basename(p).lower()]
        dirs.sort(key=lambda p: natural_key(os.path.basename(p)))
        imgs.sort(key=lambda p: natural_key(os.path.basename(p)))

        lb = self.listbox
        lb.delete(0, "end")
        self.entries = []
        if self.cwd != "":
            self.entries.append(("up", None))
            lb.insert("end", "⬆  .. (上一層)")
            lb.itemconfig("end", foreground="#5f6368")
        for d in dirs:
            self.entries.append(("dir", d))
            lb.insert("end", "📁 " + (os.path.basename(d.rstrip("\\/")) or d))
        self.images = imgs
        self._img_offset = len(self.entries)
        for p in imgs:
            self.entries.append(("img", p))
            lb.insert("end", "    " + os.path.basename(p))
        self._color_used()
        self.count_label.config(text=f"資料夾 {len(dirs)} 個，照片 {len(imgs)} 張")

        target = None
        if prev in imgs:
            target = self._img_offset + imgs.index(prev)
        elif select:
            key = os.path.normcase(os.path.abspath(select))
            target = next((i for i, (_, p) in enumerate(self.entries)
                           if p and os.path.normcase(os.path.abspath(p)) == key), None)
        if target is None:
            target = self._img_offset if imgs else min(1, len(self.entries) - 1)
        self.index = -1
        if self.entries:
            self._select(target)
        else:
            self.on_image_change(None, "此資料夾沒有照片")

    # -- 選取 -------------------------------------------------------------
    def _select(self, i):
        if not (0 <= i < len(self.entries)):
            return
        lb = self.listbox
        lb.selection_clear(0, "end")
        lb.selection_set(i)
        lb.activate(i)
        lb.see(i)
        self._on_select()

    def _on_select(self, event=None):
        sel = self.listbox.curselection()
        if not sel:
            return
        kind, path = self.entries[sel[0]]
        if kind == "img":
            idx = sel[0] - self._img_offset
            if idx != self.index:
                self.index = idx
                self.on_image_change(path)
        elif not self.images:
            self.on_image_change(None, "此資料夾沒有照片\n按 Enter 進入資料夾，Backspace 回上一層")

    def _on_activate(self, event=None):
        sel = self.listbox.curselection()
        if sel:
            kind, path = self.entries[sel[0]]
            if kind == "up":
                self.go_up()
            elif kind == "dir":
                self.open_folder(path)
        return "break"

    def show(self, idx):
        if self.images:
            idx = max(0, min(idx, len(self.images) - 1))
            self._select(self._img_offset + idx)

    def next(self, step=1):
        if self.images:
            self.show(max(self.index, -1) + step)

    def prev(self):
        if self.images:
            self.show(max(self.index, 0) - 1)

    def first(self):
        self.show(0)

    def last(self):
        self.show(len(self.images) - 1)

    # -- 查詢 -------------------------------------------------------------
    def current_path(self):
        return self.images[self.index] if 0 <= self.index < len(self.images) else None

    def current_name(self):
        p = self.current_path()
        return stem(p) if p else None

    def neighbor_path(self, step=1):
        i = self.index + step
        return self.images[i] if 0 <= self.index and 0 <= i < len(self.images) else None

    def find(self, name):
        """依名稱(不含副檔名)找圖片索引，找不到回傳 -1。"""
        for i, p in enumerate(self.images):
            if stem(p) == name:
                return i
        return -1

    # -- 已使用標記 -------------------------------------------------------
    def set_used(self, names):
        self.used = set(names)
        self._color_used()

    def _color_used(self):
        for i, (kind, path) in enumerate(self.entries):
            if kind == "img":
                self.listbox.itemconfig(i, foreground=COLOR_USED_FILE if stem(path) in self.used else "black")
