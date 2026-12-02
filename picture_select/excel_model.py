# -*- coding: utf-8 -*-
"""Excel 資料層 (不含任何介面程式)。"""
import datetime
import os
import shutil

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

from .utils import cell_text


class ExcelModel:
    def __init__(self):
        self.path = None
        self.wb = None          # 保留公式/格式，用來寫入與存檔
        self.wb_values = None   # data_only，用來顯示公式計算結果
        self.ws = None
        self.header_row = 1
        self.data = []          # data[r-1][c-1] 顯示用快取
        self.max_col = 0
        self.dirty = False

    # -- 開啟 ------------------------------------------------------------
    @property
    def loaded(self):
        return self.wb is not None

    @property
    def filename(self):
        return os.path.basename(self.path) if self.path else ""

    def load(self, path):
        ext = os.path.splitext(path)[1].lower()
        if ext == ".xls":
            raise ValueError("不支援舊版 .xls，請先在 Excel 另存為 .xlsx")
        self.wb = openpyxl.load_workbook(path, keep_vba=(ext == ".xlsm"))
        self.wb_values = openpyxl.load_workbook(path, data_only=True)
        self.path = path
        self.dirty = False

    @property
    def sheet_names(self):
        return self.wb.sheetnames if self.wb else []

    def select_sheet(self, name):
        self.ws = self.wb[name]
        rows = [list(r) for r in self.wb_values[name].iter_rows(values_only=True)]
        while rows and all(v is None or str(v).strip() == "" for v in rows[-1]):
            rows.pop()  # 去掉尾端空白列
        self.max_col = max(max((len(r) for r in rows), default=0), self.ws.max_column)
        for r in rows:
            r.extend([None] * (self.max_col - len(r)))
        self.data = rows

    # -- 讀取 ------------------------------------------------------------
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

    def text(self, row, col):
        return cell_text(self.get(row, col)).strip()

    def header(self, col):
        return cell_text(self.get(self.header_row, col)).replace("\n", " ")

    def data_rows(self):
        return range(self.header_row + 1, len(self.data) + 1)

    def progress_counts(self, far, near):
        """回傳 (總列數, 已填列數, 遠近皆填列數, 僅填一欄列數)。"""
        if not self.loaded:
            return 0, 0, 0, 0
        total = both = single = 0
        for r in self.data_rows():
            total += 1
            f_val, n_val = bool(self.text(r, far)), bool(self.text(r, near))
            if f_val and n_val:
                both += 1
            elif f_val or n_val:
                single += 1
        return total, both + single, both, single

    def used_names(self, far, near):
        """回傳 {照片名稱: ["第5列遠", ...]}。"""
        used = {}
        for r in self.data_rows():
            for c, label in ((far, "遠"), (near, "近")):
                v = self.text(r, c)
                if v:
                    used.setdefault(v, []).append(f"第{r}列{label}")
        return used

    # -- 寫入 ------------------------------------------------------------
    def set(self, row, col, value):
        cell = self.ws.cell(row=row, column=col)
        if isinstance(cell, MergedCell):
            raise ValueError(f"{get_column_letter(col)}{row} 是合併儲存格的一部分，無法寫入")
        cell.value = value
        self.ensure_size(row, col)
        self.data[row - 1][col - 1] = value
        self.dirty = True

    def apply(self, changes):
        """一次寫入多格 [(row, col, value)]；任何一格失敗就全部還原。回傳 [(row, col, 舊值)]。"""
        done = []
        try:
            for r, c, v in changes:
                old = self.get(r, c)
                self.set(r, c, v)
                done.append((r, c, old))
        except ValueError:
            for r, c, old in reversed(done):
                self.set(r, c, old)
            raise
        return done

    def save(self, backup=False):
        if backup and os.path.exists(self.path):
            base, ext = os.path.splitext(self.path)
            stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            shutil.copy2(self.path, f"{base}_備份_{stamp}{ext}")
        self.wb.save(self.path)
        self.dirty = False
