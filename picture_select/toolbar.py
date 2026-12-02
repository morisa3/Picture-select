# -*- coding: utf-8 -*-
"""上方工具列：Excel 檔案、工作表、欄位設定。"""
import tkinter as tk
from tkinter import ttk


class Toolbar(ttk.Frame):
    """
    commands: dict，鍵為 open/save/apply/sheet/help
    設定值以 tk 變數公開：sheet_var, header_var, far_var, near_var, offset_var, show_cols_var
    """

    def __init__(self, master, cfg, commands):
        super().__init__(master, padding=(4, 4))
        self.sheet_var = tk.StringVar(value=cfg["sheet"])
        self.header_var = tk.IntVar(value=cfg["header_row"])
        self.far_var = tk.StringVar(value=cfg["far_col"])
        self.near_var = tk.StringVar(value=cfg["near_col"])
        self.offset_var = tk.IntVar(value=cfg["offset"])
        self.show_cols_var = tk.StringVar(value=cfg["show_cols"])
        self.file_var = tk.StringVar(value="(未開啟 Excel)")
        self._build(commands)

    def _build(self, cmd):
        ttk.Button(self, text="開啟 Excel (Ctrl+O)", command=cmd["open"]).pack(side="left")
        ttk.Button(self, text="儲存 (Ctrl+S)", command=cmd["save"]).pack(side="left", padx=(4, 8))
        ttk.Label(self, textvariable=self.file_var, width=26, foreground="#444").pack(side="left")

        def label(text):
            ttk.Label(self, text=text).pack(side="left", padx=(10, 2))

        label("工作表")
        self.sheet_combo = ttk.Combobox(self, textvariable=self.sheet_var, state="readonly", width=14)
        self.sheet_combo.pack(side="left")
        self.sheet_combo.bind("<<ComboboxSelected>>", lambda e: cmd["sheet"]())

        inputs = []
        for text, widget in (
            ("標題列", lambda: ttk.Spinbox(self, from_=1, to=50, textvariable=self.header_var, width=4)),
            ("遠照欄", lambda: ttk.Entry(self, textvariable=self.far_var, width=4)),
            ("近照欄", lambda: ttk.Entry(self, textvariable=self.near_var, width=4)),
            ("連號差", lambda: ttk.Spinbox(self, from_=-20, to=20, textvariable=self.offset_var, width=4)),
            ("顯示欄位", lambda: ttk.Entry(self, textvariable=self.show_cols_var, width=14)),
        ):
            label(text)
            w = widget()
            w.pack(side="left")
            inputs.append(w)
        ttk.Button(self, text="套用設定", command=cmd["apply"]).pack(side="left", padx=6)
        ttk.Button(self, text="快捷鍵 (F1)", command=cmd["help"]).pack(side="right")
        for w in inputs:  # 輸入框按 Enter 直接套用
            w.bind("<Return>", lambda e: cmd["apply"]())

    def set_file(self, name, sheets):
        self.file_var.set(name)
        self.sheet_combo["values"] = sheets

    def offset(self):
        try:
            return int(self.offset_var.get())
        except (tk.TclError, ValueError):
            return 1

    def values(self):
        return {
            "sheet": self.sheet_var.get(),
            "header_row": self._int(self.header_var, 1),
            "far_col": self.far_var.get().strip().upper(),
            "near_col": self.near_var.get().strip().upper(),
            "offset": self.offset(),
            "show_cols": self.show_cols_var.get(),
        }

    @staticmethod
    def _int(var, default):
        try:
            return int(var.get())
        except (tk.TclError, ValueError):
            return default
