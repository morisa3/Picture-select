# -*- coding: utf-8 -*-
"""上方精簡工具列：開啟/儲存 Excel、工作表切換、鎖定欄位膠囊、設定與快捷鍵。"""
from __future__ import annotations

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QFontMetrics
from PySide6.QtWidgets import (
    QComboBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QSizePolicy,
    QStyle,
    QWidget,
)


class Toolbar(QWidget):
    open_clicked = Signal()
    save_clicked = Signal()
    reload_clicked = Signal()
    sheet_changed = Signal(str)
    settings_clicked = Signal()
    help_clicked = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("TopBar")
        self.setFixedHeight(48)
        self._full_filename = ""
        self._build()

    def _build(self):
        lay = QHBoxLayout(self)
        lay.setContentsMargins(12, 6, 12, 6)
        lay.setSpacing(8)

        self.open_btn = QPushButton("開啟 Excel")
        self.open_btn.setProperty("variant", "primary")
        self.open_btn.setToolTip("開啟 Excel 活頁簿 (Ctrl+O)")
        self.open_btn.setFocusPolicy(Qt.NoFocus)
        self.open_btn.clicked.connect(self.open_clicked)
        lay.addWidget(self.open_btn)

        self.save_btn = QPushButton("儲存")
        self.save_btn.setToolTip("儲存 Excel 變更 (Ctrl+S)")
        self.save_btn.setFocusPolicy(Qt.NoFocus)
        self.save_btn.clicked.connect(self.save_clicked)
        lay.addWidget(self.save_btn)

        self.reload_btn = QPushButton()
        self.reload_btn.setIcon(self.style().standardIcon(QStyle.SP_BrowserReload))
        self.reload_btn.setProperty("variant", "icon")
        self.reload_btn.setToolTip("從硬碟重新載入目前 Excel 檔案 (Ctrl+R)")
        self.reload_btn.setFixedWidth(30)
        self.reload_btn.setEnabled(False)
        self.reload_btn.setFocusPolicy(Qt.NoFocus)
        self.reload_btn.clicked.connect(self.reload_clicked)
        lay.addWidget(self.reload_btn)

        self.file_label = QLabel("尚未開啟 Excel")
        self.file_label.setStyleSheet("font-weight: 600; color: #475569; padding: 0 4px;")
        self.file_label.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        self.file_label.setMaximumWidth(280)
        lay.addWidget(self.file_label)

        sep = QFrame()
        sep.setFrameShape(QFrame.VLine)
        sep.setStyleSheet("color: #DCE2EA;")
        sep.setFixedHeight(20)
        lay.addWidget(sep)

        sheet_lbl = QLabel("工作表")
        sheet_lbl.setObjectName("MutedLabel")
        lay.addWidget(sheet_lbl)

        self.sheet_combo = QComboBox()
        self.sheet_combo.setMinimumWidth(130)
        self.sheet_combo.setMaximumWidth(240)
        self.sheet_combo.setSizeAdjustPolicy(QComboBox.AdjustToContents)
        self.sheet_combo.setFocusPolicy(Qt.NoFocus)
        self.sheet_combo.currentTextChanged.connect(self._on_sheet_changed)
        lay.addWidget(self.sheet_combo)

        lay.addStretch(1)

        # 鎖定欄位膠囊：一眼看到目前鎖定的遠照 / 近照 / 連號差，點擊即可修改
        self.lock_btn = QPushButton("鎖定：遠照 I · 近照 J · 連號 +1")
        self.lock_btn.setProperty("variant", "lockPill")
        self.lock_btn.setCursor(Qt.PointingHandCursor)
        self.lock_btn.setToolTip("點擊調整鎖定欄位、標題列、連號差與顯示欄位 (Ctrl+,)")
        self.lock_btn.setFocusPolicy(Qt.NoFocus)
        self.lock_btn.clicked.connect(self.settings_clicked)
        lay.addWidget(self.lock_btn)

        self.settings_btn = QPushButton("設定")
        self.settings_btn.setProperty("variant", "subtle")
        self.settings_btn.setToolTip("欄位鎖定、備份與自動存檔設定 (Ctrl+,)")
        self.settings_btn.setFocusPolicy(Qt.NoFocus)
        self.settings_btn.clicked.connect(self.settings_clicked)
        lay.addWidget(self.settings_btn)

        self.help_btn = QPushButton("快捷鍵 (F1)")
        self.help_btn.setProperty("variant", "subtle")
        self.help_btn.setToolTip("查看所有快捷鍵說明 (F1)")
        self.help_btn.setFocusPolicy(Qt.NoFocus)
        self.help_btn.clicked.connect(self.help_clicked)
        lay.addWidget(self.help_btn)

    def _on_sheet_changed(self, text: str):
        if text:
            self.sheet_changed.emit(text)

    def set_file(self, filename: str, full_path: str, sheets: list[str], current_sheet: str):
        self._full_filename = filename
        fm = QFontMetrics(self.file_label.font())
        elided = fm.elidedText(filename, Qt.ElideMiddle, 260)
        self.file_label.setText(elided)
        self.file_label.setStyleSheet("font-weight: 600; color: #0F172A; padding: 0 4px;")
        self.file_label.setToolTip(full_path)

        self.reload_btn.setEnabled(bool(full_path))
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.sheet_combo.addItems(sheets)
        if current_sheet in sheets:
            self.sheet_combo.setCurrentText(current_sheet)
        self.sheet_combo.blockSignals(False)

    def set_lock_summary(self, far_letter: str, near_letter: str, offset: int, show_cols: str = ""):
        sign = f"+{offset}" if offset >= 0 else str(offset)
        extra = f" · 顯示 {show_cols.strip()}" if (show_cols or "").strip() else ""
        self.lock_btn.setText(f"鎖定：遠照 {far_letter} · 近照 {near_letter} · 連號 {sign}{extra}")

    def set_dirty(self, dirty: bool):
        self.save_btn.setText("儲存 ●" if dirty else "儲存")
        self.save_btn.setProperty("variant", "saveDirty" if dirty else "")
        self.save_btn.style().unpolish(self.save_btn)
        self.save_btn.style().polish(self.save_btn)
