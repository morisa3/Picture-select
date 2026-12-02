# -*- coding: utf-8 -*-
"""下方全寬 Excel 表格元件：自動欄寬防截字、遠近照欄置左標示、篩選與進度條、右鍵鎖定欄位。"""
from __future__ import annotations

from openpyxl.utils import get_column_letter
from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QFontMetrics
from PySide6.QtWidgets import (
    QAbstractItemView,
    QButtonGroup,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMenu,
    QProgressBar,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from .config import COLOR_ACCENT, COLOR_DONE_BOTH, COLOR_DONE_FAR, COLOR_SUCCESS
from .utils import cell_text


class _ExcelTableModel(QAbstractTableModel):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.excel = None
        self.cols: list[int] = []       # 顯示順序的 Excel 欄號 (1-based)
        self.rows: list[int] = []       # 篩選後的 Excel 列號 (1-based)
        self.far: int = 9
        self.near: int = 10

    def configure(self, excel, cols: list[int], rows: list[int], far: int, near: int):
        self.beginResetModel()
        self.excel = excel
        self.cols = list(cols)
        self.rows = list(rows)
        self.far = far
        self.near = near
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self.rows)

    def columnCount(self, parent=QModelIndex()) -> int:
        return 0 if parent.isValid() else (1 + len(self.cols) if self.excel else 0)

    def excel_row(self, view_row: int) -> int | None:
        return self.rows[view_row] if 0 <= view_row < len(self.rows) else None

    def view_row(self, excel_row: int) -> int | None:
        try:
            return self.rows.index(excel_row)
        except ValueError:
            return None

    def excel_col(self, section: int) -> int | None:
        if section <= 0 or section > len(self.cols):
            return None
        return self.cols[section - 1]

    def headerData(self, section: int, orientation: Qt.Orientation, role=Qt.DisplayRole):
        if orientation != Qt.Horizontal or self.excel is None:
            return None
        if section == 0:
            if role == Qt.DisplayRole:
                return "列"
            if role == Qt.TextAlignmentRole:
                return Qt.AlignCenter
            return None

        c = self.cols[section - 1]
        letter = get_column_letter(c)
        title = self.excel.header(c)

        if role == Qt.DisplayRole:
            if c == self.far:
                return f"★{letter} 遠照" + ("" if title in ("", "遠照") else f" ({title})")
            if c == self.near:
                return f"★{letter} 近照" + ("" if title in ("", "近照") else f" ({title})")
            return f"{letter} {title}" if title else letter
        if role == Qt.ForegroundRole:
            if c == self.far:
                return QBrush(QColor(COLOR_ACCENT))
            if c == self.near:
                return QBrush(QColor(COLOR_SUCCESS))
        if role == Qt.ToolTipRole:
            return f"欄位 {letter}：{title or '(無標題)'}\n右鍵可設為遠照欄或近照欄"
        return None

    def data(self, index: QModelIndex, role=Qt.DisplayRole):
        if not index.isValid() or self.excel is None:
            return None
        r = self.rows[index.row()]
        col_idx = index.column()

        if role == Qt.DisplayRole:
            if col_idx == 0:
                return str(r)
            c = self.cols[col_idx - 1]
            return cell_text(self.excel.get(r, c)).replace("\n", " ")

        if role == Qt.ToolTipRole:
            if col_idx == 0:
                return f"Excel 第 {r} 列"
            c = self.cols[col_idx - 1]
            txt = cell_text(self.excel.get(r, c))
            return txt if txt else None

        if role == Qt.TextAlignmentRole:
            if col_idx == 0:
                return Qt.AlignCenter
            return Qt.AlignVCenter | Qt.AlignLeft

        if role == Qt.FontRole and col_idx > 0:
            c = self.cols[col_idx - 1]
            if c in (self.far, self.near):
                f = QFont()
                f.setBold(True)
                return f

        if role == Qt.ForegroundRole and col_idx > 0:
            c = self.cols[col_idx - 1]
            if c == self.far and self.excel.text(r, c):
                return QBrush(QColor(COLOR_ACCENT))
            if c == self.near and self.excel.text(r, c):
                return QBrush(QColor(COLOR_SUCCESS))

        if role == Qt.BackgroundRole:
            f_val = self.excel.text(r, self.far)
            n_val = self.excel.text(r, self.near)
            if f_val and n_val:
                return QBrush(QColor(COLOR_DONE_BOTH))
            if f_val or n_val:
                return QBrush(QColor(COLOR_DONE_FAR))
        return None

    def refresh_excel_row(self, excel_row: int):
        vr = self.view_row(excel_row)
        if vr is not None:
            tl = self.index(vr, 0)
            br = self.index(vr, self.columnCount() - 1)
            self.dataChanged.emit(tl, br)


class ExcelTable(QFrame):
    row_changed = Signal(object)       # int (Excel row) or None
    lock_column_requested = Signal(str, int)  # ("far"|"near", col_index)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("PanelCard")
        self.excel = None
        self.show_cols = None
        self.far = 9
        self.near = 10
        self.current_row: int | None = None
        self._filter_mode = "all"  # "all" | "empty" | "filled"

        self.table_model = _ExcelTableModel(self)
        self._build()

    def _build(self):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        # 上方精簡標頭列：篩選切換 + 進度條 + 簡潔色標提示
        header = QWidget()
        header.setObjectName("TableHeader")
        header.setFixedHeight(38)
        hlay = QHBoxLayout(header)
        hlay.setContentsMargins(12, 4, 12, 4)
        hlay.setSpacing(8)

        title = QLabel("Excel 表單")
        title.setStyleSheet("font-weight: 700; color: #0F172A;")
        hlay.addWidget(title)

        self._filter_group = QButtonGroup(self)
        self._filter_group.setExclusive(True)
        self.btn_all = self._make_filter_btn("全部", "all", checked=True)
        self.btn_empty = self._make_filter_btn("未填", "empty")
        self.btn_filled = self._make_filter_btn("已填", "filled")
        for b in (self.btn_all, self.btn_empty, self.btn_filled):
            hlay.addWidget(b)

        hlay.addStretch(1)

        legend = QLabel(
            f'<span style="color:#059669;">■</span> 缺失（遠+近）&nbsp;&nbsp;'
            f'<span style="color:#2563EB;">■</span> 良好/無法檢測（遠）&nbsp;&nbsp;'
            f'<span style="color:#94A3B8;">｜右鍵欄名可鎖定欄位</span>'
        )
        legend.setStyleSheet("font-size: 12px; color: #64748B;")
        hlay.addWidget(legend)

        self.progress_bar = QProgressBar()
        self.progress_bar.setFixedWidth(100)
        self.progress_bar.setTextVisible(False)
        self.progress_bar.setRange(0, 1)
        self.progress_bar.setValue(0)
        hlay.addWidget(self.progress_bar)

        self.progress_label = QLabel("0 / 0")
        self.progress_label.setStyleSheet("font-size: 12px; font-weight: 600; color: #334155;")
        hlay.addWidget(self.progress_label)

        lay.addWidget(header)

        # 表格主體
        self.view = QTableView()
        self.view.setObjectName("ExcelView")
        self.view.setModel(self.table_model)
        self.view.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.view.setSelectionMode(QAbstractItemView.SingleSelection)
        self.view.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.view.setWordWrap(False)
        self.view.setAlternatingRowColors(False)
        self.view.verticalHeader().setVisible(False)
        self.view.verticalHeader().setDefaultSectionSize(30)
        self.view.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.view.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)

        hh = self.view.horizontalHeader()
        hh.setHighlightSections(False)
        hh.setStretchLastSection(False)
        hh.setSectionResizeMode(QHeaderView.Interactive)
        hh.setContextMenuPolicy(Qt.CustomContextMenu)
        hh.customContextMenuRequested.connect(self._on_header_context_menu)

        self.view.selectionModel().currentRowChanged.connect(self._on_selection_changed)
        lay.addWidget(self.view, 1)

    def _make_filter_btn(self, text: str, mode: str, checked: bool = False) -> QPushButton:
        b = QPushButton(text)
        b.setProperty("variant", "seg")
        b.setCheckable(True)
        b.setChecked(checked)
        b.setFocusPolicy(Qt.NoFocus)
        b.clicked.connect(lambda _=False, m=mode: self._set_filter(m))
        self._filter_group.addButton(b)
        return b

    def _set_filter(self, mode: str):
        if mode == self._filter_mode:
            return
        self._filter_mode = mode
        if self.excel and self.excel.loaded:
            self._rebuild_rows(keep_row=self.current_row)

    # -- 建立與更新 -------------------------------------------------------
    def build(self, excel, show_cols, far: int, near: int):
        self.excel = excel
        self.show_cols = show_cols
        self.far = far
        self.near = near
        self._rebuild_rows(keep_row=self.current_row, resize_cols=True)

    def _visible_cols(self) -> list[int]:
        if not self.excel:
            return []
        base = list(range(1, self.excel.max_col + 1)) if self.show_cols is None else list(self.show_cols)
        return [self.far, self.near] + [c for c in base if c not in (self.far, self.near)]

    def _filtered_rows(self) -> list[int]:
        if not self.excel:
            return []
        out = []
        for r in self.excel.data_rows():
            filled = bool(self.excel.text(r, self.far) or self.excel.text(r, self.near))
            if self._filter_mode == "empty" and filled:
                continue
            if self._filter_mode == "filled" and not filled:
                continue
            out.append(r)
        return out

    def _rebuild_rows(self, keep_row=None, resize_cols: bool = False):
        if not self.excel or not self.excel.loaded:
            self.table_model.configure(None, [], [], self.far, self.near)
            self.current_row = None
            self.update_progress()
            self.row_changed.emit(None)
            return

        cols = self._visible_cols()
        rows = self._filtered_rows()
        self.table_model.configure(self.excel, cols, rows, self.far, self.near)
        self.update_progress()

        if resize_cols:
            self.auto_fit_columns()

        if rows:
            target = keep_row if keep_row in rows else rows[0]
            self.select(target)
        else:
            self.current_row = None
            self.row_changed.emit(None)

    def auto_fit_columns(self):
        """依標頭與資料內容智慧計算欄寬，避免日期、人名與缺失敘述被切字。"""
        if not self.excel:
            return
        fm = QFontMetrics(self.view.font())
        hfm = QFontMetrics(self.view.horizontalHeader().font())

        self.view.setColumnWidth(0, 52)
        sample_rows = self.table_model.rows[:200]
        for idx, c in enumerate(self.table_model.cols, start=1):
            head_txt = str(self.table_model.headerData(idx, Qt.Horizontal, Qt.DisplayRole) or "")
            w = hfm.horizontalAdvance(head_txt) + 28
            for r in sample_rows:
                txt = cell_text(self.excel.get(r, c)).replace("\n", " ")
                if txt:
                    w = max(w, fm.horizontalAdvance(txt) + 26)
            if c in (self.far, self.near):
                w = max(135, min(w, 220))
            else:
                w = max(72, min(w, 400))
            self.view.setColumnWidth(idx, w)

    def update_progress(self):
        if not self.excel or not self.excel.loaded:
            self.btn_all.setText("全部")
            self.btn_empty.setText("未填")
            self.btn_filled.setText("已填")
            self.progress_bar.setRange(0, 1)
            self.progress_bar.setValue(0)
            self.progress_label.setText("0 / 0")
            return

        total, filled, _both, _single = self.excel.progress_counts(self.far, self.near)
        empty = max(0, total - filled)
        self.btn_all.setText(f"全部 ({total})")
        self.btn_empty.setText(f"未填 ({empty})")
        self.btn_filled.setText(f"已填 ({filled})")
        self.progress_bar.setRange(0, max(total, 1))
        self.progress_bar.setValue(filled)
        pct = int(round(filled / total * 100)) if total else 0
        self.progress_label.setText(f"{filled} / {total} ({pct}%)")

    def refresh_row(self, excel_row: int):
        self.table_model.refresh_excel_row(excel_row)
        self.update_progress()

    # -- 右鍵標頭選單（鎖定指定欄位）--------------------------------------
    def _on_header_context_menu(self, pos):
        hh = self.view.horizontalHeader()
        section = hh.logicalIndexAt(pos)
        c = self.table_model.excel_col(section)
        menu = QMenu(self)
        if c is not None:
            letter = get_column_letter(c)
            act_far = menu.addAction(f"鎖定 {letter} 欄為「遠照欄」")
            act_near = menu.addAction(f"鎖定 {letter} 欄為「近照欄」")
            act_far.setEnabled(c != self.far)
            act_near.setEnabled(c != self.near)
            act_far.triggered.connect(lambda: self.lock_column_requested.emit("far", c))
            act_near.triggered.connect(lambda: self.lock_column_requested.emit("near", c))
            menu.addSeparator()
        act_fit = menu.addAction("自動調整所有欄寬")
        act_fit.triggered.connect(self.auto_fit_columns)
        menu.exec(hh.mapToGlobal(pos))

    # -- 選取與導覽 -------------------------------------------------------
    def _on_selection_changed(self, current: QModelIndex, _previous: QModelIndex):
        if not current.isValid():
            return
        r = self.table_model.excel_row(current.row())
        if r != self.current_row:
            self.current_row = r
            self.row_changed.emit(r)

    def select(self, excel_row: int):
        vr = self.table_model.view_row(excel_row)
        if vr is None:
            return
        idx = self.table_model.index(vr, 0)
        self.view.selectionModel().blockSignals(True)
        self.view.selectRow(vr)
        self.view.setCurrentIndex(idx)
        self.view.selectionModel().blockSignals(False)
        self.view.scrollTo(idx, QAbstractItemView.PositionAtCenter)
        self.current_row = excel_row
        self.row_changed.emit(excel_row)

    def next_row(self):
        if self.current_row is None or not self.table_model.rows:
            return
        vr = self.table_model.view_row(self.current_row)
        if vr is not None and vr + 1 < len(self.table_model.rows):
            self.select(self.table_model.rows[vr + 1])

    def prev_row(self):
        if self.current_row is None or not self.table_model.rows:
            return
        vr = self.table_model.view_row(self.current_row)
        if vr is not None and vr - 1 >= 0:
            self.select(self.table_model.rows[vr - 1])

    def next_empty(self) -> str:
        """跳到下一個遠照欄空白的列；回傳 'found' / 'wrapped' / 'none'。"""
        if not self.excel or not self.table_model.rows:
            return "none"
        rows = self.table_model.rows
        start = self.current_row or 0
        for r in rows:
            if r > start and not self.excel.text(r, self.far):
                self.select(r)
                return "found"
        for r in rows:
            if not self.excel.text(r, self.far):
                self.select(r)
                return "wrapped"
        return "none"
