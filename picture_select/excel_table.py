# -*- coding: utf-8 -*-
"""Excel 表格元件：顯示工作表內容，遠照/近照欄固定在最左側。"""
import tkinter as tk
from tkinter import ttk

from openpyxl.utils import get_column_letter

from .config import COLOR_DONE_BOTH, COLOR_DONE_FAR
from .utils import cell_text


class ExcelTable(ttk.Frame):
    """on_row_change(row) 選取列改變時呼叫。"""

    def __init__(self, master, on_row_change=None):
        super().__init__(master)
        self.on_row_change = on_row_change or (lambda r: None)
        self.model = None
        self.cols = []
        self.far = self.near = None
        self.current_row = None

        self.tree = ttk.Treeview(self, show="headings", selectmode="browse")
        vs = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        hs = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self.tree.tag_configure("both", background=COLOR_DONE_BOTH)
        self.tree.tag_configure("far", background=COLOR_DONE_FAR)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

    def build(self, model, show_cols, far, near):
        """重建表格。show_cols=None 代表全部欄位。"""
        self.model, self.far, self.near = model, far, near
        if show_cols is None:
            show_cols = list(range(1, model.max_col + 1))
        self.cols = [far, near] + [c for c in show_cols if c not in (far, near)]

        keep = self.current_row
        tree = self.tree
        tree.delete(*tree.get_children())
        tree.configure(columns=["_row"] + [f"c{c}" for c in self.cols])
        tree.heading("_row", text="列")
        tree.column("_row", width=48, minwidth=40, stretch=False, anchor="e")
        for c in self.cols:
            letter, title = get_column_letter(c), model.header(c)
            if c in (far, near):
                kind = "遠照" if c == far else "近照"
                head = f"★{letter} {kind}" + ("" if title in ("", kind) else f" {title}")
                width = 130
            else:
                head, width = f"{letter} {title}", min(max(70, len(title) * 16 + 30), 260)
            tree.heading(f"c{c}", text=head)
            tree.column(f"c{c}", width=width, minwidth=40, stretch=False)
        for r in model.data_rows():
            tree.insert("", "end", iid=str(r), values=self._values(r), tags=self._tags(r))

        rows = tree.get_children()
        if rows:
            self.select(keep if keep and tree.exists(str(keep)) else int(rows[0]))
        else:
            self.current_row = None
            self.on_row_change(None)

    def clear(self):
        self.tree.delete(*self.tree.get_children())
        self.current_row = None

    def _values(self, r):
        return [r] + [cell_text(self.model.get(r, c)).replace("\n", " ⏎ ") for c in self.cols]

    def _tags(self, r):
        far, near = self.model.text(r, self.far), self.model.text(r, self.near)
        if far and near:
            return ("both",)
        return ("far",) if (far or near) else ()

    def refresh_row(self, r):
        if self.tree.exists(str(r)):
            self.tree.item(str(r), values=self._values(r), tags=self._tags(r))

    # -- 選取 -------------------------------------------------------------
    def _on_select(self, event=None):
        sel = self.tree.selection()
        if sel:
            self.current_row = int(sel[0])
            self.on_row_change(self.current_row)

    def select(self, r):
        iid = str(r)
        if not self.tree.exists(iid):
            return
        self.tree.selection_set(iid)
        self.tree.focus(iid)
        self.tree.see(iid)
        if self.current_row != r:
            self.current_row = r
        self.on_row_change(r)

    def next(self):
        if self.current_row is not None:
            nxt = self.tree.next(str(self.current_row))
            if nxt:
                self.select(int(nxt))

    def prev(self):
        if self.current_row is not None:
            prv = self.tree.prev(str(self.current_row))
            if prv:
                self.select(int(prv))

    def next_empty(self):
        """跳到下一個遠照欄空白的列；回傳 'found' / 'wrapped' / 'none'。"""
        if not self.model:
            return "none"
        rows = [int(i) for i in self.tree.get_children()]
        start = self.current_row or 0
        for r in rows:
            if r > start and not self.model.text(r, self.far):
                self.select(r)
                return "found"
        for r in rows:
            if not self.model.text(r, self.far):
                self.select(r)
                return "wrapped"
        return "none"
