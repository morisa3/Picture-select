# -*- coding: utf-8 -*-
"""Excel 資料層 (不含任何介面程式)：讀寫、插入/刪除列、樣式繼承與合併儲存格保護。"""
from __future__ import annotations

from copy import copy
import datetime
import os
import re
import shutil

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

from .utils import cell_text

_INT_RE = re.compile(r"^-?(?:0|[1-9]\d*)$")
_FLOAT_RE = re.compile(r"^-?(?:0|[1-9]\d*)\.\d+$")


def coerce_cell_value(raw_text: str, old_value=None, force_text: bool = False):
    """將使用者編輯後的文字轉成合適的 Excel 型別（避免數字變文字，同時保留 0001 等前導零）。"""
    if raw_text is None:
        return None
    s = str(raw_text)
    if s.strip() == "":
        return None
    if force_text:
        return s.strip()
    stripped = s.strip()
    # 原本是數值或原本為空，且輸入為不含前導零的合法數字，存回數值型別
    if old_value is None or isinstance(old_value, (int, float)) and not isinstance(old_value, bool):
        if _INT_RE.match(stripped):
            return int(stripped)
        if _FLOAT_RE.match(stripped):
            return float(stripped)
    return s


class ExcelModel:
    def __init__(self):
        self.path = None
        self.wb = None          # 保留公式/格式，用來寫入與存檔
        self.wb_values = None   # data_only，用來顯示公式計算結果
        self.ws = None
        self.sheet_name = ""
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
        self.sheet_name = name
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

    # -- 寫入儲存格 -------------------------------------------------------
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

    # -- 插入 / 刪除列（保留格式與合併儲存格位移） --------------------------
    @staticmethod
    def _snapshot_cell_style(cell):
        if not cell.has_style:
            return None
        return {
            "font": copy(cell.font),
            "border": copy(cell.border),
            "fill": copy(cell.fill),
            "number_format": cell.number_format,
            "protection": copy(cell.protection),
            "alignment": copy(cell.alignment),
        }

    @staticmethod
    def _apply_cell_style(cell, style_dict):
        if not style_dict:
            return
        cell.font = copy(style_dict["font"])
        cell.border = copy(style_dict["border"])
        cell.fill = copy(style_dict["fill"])
        cell.number_format = style_dict["number_format"]
        cell.protection = copy(style_dict["protection"])
        cell.alignment = copy(style_dict["alignment"])

    def insert_row(self, row_idx: int, values: dict[int, object] | None = None,
                   style_from_row: int | None = None, styles_snapshot=None,
                   row_height: float | None = None):
        """在 row_idx (1-based) 插入一列，移位下方合併儲存格並繼承相鄰資料列樣式。"""
        if not self.loaded or self.ws is None:
            raise ValueError("尚未開啟 Excel")
        if row_idx <= self.header_row:
            raise ValueError("不可在標題列或標題列上方插入資料列")

        # 檢查跨列合併儲存格，避免插入破壞結構
        merged_to_shift = []
        for rng in list(self.ws.merged_cells.ranges):
            if rng.min_row < row_idx <= rng.max_row:
                raise ValueError(f"第 {row_idx} 列位於跨列合併儲存格 ({rng.coord}) 內部，無法插入新列")
            if rng.min_row >= row_idx:
                merged_to_shift.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))

        for min_r, min_c, max_r, max_c in merged_to_shift:
            self.ws.unmerge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=max_c)

        # 記錄欲複製的樣式（在 insert_rows 前先取好，避免列號位移混亂）
        if styles_snapshot is None and style_from_row and style_from_row > self.header_row:
            styles_snapshot = [
                self._snapshot_cell_style(self.ws.cell(row=style_from_row, column=c))
                for c in range(1, self.max_col + 1)
            ]
            if row_height is None:
                row_height = self.ws.row_dimensions[style_from_row].height

        # 若插入位置在既有資料範圍內，真正執行 ws.insert_rows；否則直接附加於尾端
        if row_idx <= len(self.data):
            self.ws.insert_rows(row_idx, amount=1)

        for min_r, min_c, max_r, max_c in merged_to_shift:
            self.ws.merge_cells(
                start_row=min_r + 1, start_column=min_c,
                end_row=max_r + 1, end_column=max_c,
            )

        # 確保快取陣列大小並插入新列
        while len(self.data) < row_idx - 1:
            self.data.append([None] * self.max_col)
        new_row_data = [None] * self.max_col
        self.data.insert(row_idx - 1, new_row_data)

        # 套用樣式與列高
        if styles_snapshot:
            for c, st in enumerate(styles_snapshot, start=1):
                if st:
                    self._apply_cell_style(self.ws.cell(row=row_idx, column=c), st)
        if row_height is not None:
            self.ws.row_dimensions[row_idx].height = row_height

        # 寫入初始欄位值
        if values:
            for c, v in values.items():
                if v is not None:
                    self.set(row_idx, c, v)

        self.dirty = True

    def delete_row(self, row_idx: int) -> dict:
        """刪除 row_idx (1-based) 並回傳還原快照（供 Ctrl+Z 復原）。"""
        if not self.loaded or self.ws is None:
            raise ValueError("尚未開啟 Excel")
        if row_idx <= self.header_row or row_idx > len(self.data):
            raise ValueError(f"無法刪除第 {row_idx} 列")

        merged_to_shift = []
        merged_on_row = []
        for rng in list(self.ws.merged_cells.ranges):
            if rng.min_row <= row_idx <= rng.max_row:
                if rng.min_row != rng.max_row:
                    raise ValueError(f"第 {row_idx} 列屬於跨列合併儲存格 ({rng.coord})，無法刪除")
                merged_on_row.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))
            elif rng.min_row > row_idx:
                merged_to_shift.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))

        # 儲存快照（欄位值、樣式、列高、單列合併）
        snapshot = {
            "row_idx": row_idx,
            "values": {c: self.ws.cell(row=row_idx, column=c).value for c in range(1, self.max_col + 1)},
            "styles": [
                self._snapshot_cell_style(self.ws.cell(row=row_idx, column=c))
                for c in range(1, self.max_col + 1)
            ],
            "height": self.ws.row_dimensions[row_idx].height,
            "merges": merged_on_row,
        }

        for min_r, min_c, max_r, max_c in merged_on_row + merged_to_shift:
            self.ws.unmerge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=max_c)

        self.ws.delete_rows(row_idx, amount=1)

        for min_r, min_c, max_r, max_c in merged_to_shift:
            self.ws.merge_cells(
                start_row=min_r - 1, start_column=min_c,
                end_row=max_r - 1, end_column=max_c,
            )

        self.data.pop(row_idx - 1)
        self.dirty = True
        return snapshot

    def restore_row(self, snapshot: dict):
        """從 delete_row 回傳的快照完整還原該列（包含值、樣式與單列合併）。"""
        row_idx = snapshot["row_idx"]
        self.insert_row(
            row_idx,
            values=snapshot["values"],
            styles_snapshot=snapshot["styles"],
            row_height=snapshot["height"],
        )
        for min_r, min_c, max_r, max_c in snapshot.get("merges", ()):
            self.ws.merge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=max_c)

    # -- 存檔 ------------------------------------------------------------
    def save(self, backup=False):
        if backup and os.path.exists(self.path):
            base, ext = os.path.splitext(self.path)
            stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            shutil.copy2(self.path, f"{base}_備份_{stamp}{ext}")
        self.wb.save(self.path)
        self.dirty = False
