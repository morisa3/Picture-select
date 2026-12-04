# -*- coding: utf-8 -*-
"""設定對話框（鎖定欄位與偏好）、整列編輯/新增對話框、快捷鍵說明對話框。"""
from __future__ import annotations

from openpyxl.utils import get_column_letter
from PySide6.QtCore import Qt
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from .config import APP_TITLE, COLOR_ACCENT, COLOR_SUCCESS, COLOR_TEXT_MUTED, SHORTCUTS
from .utils import col_index, parse_columns

_MULTILINE_KEYWORDS = ("缺失", "敘述", "說明", "備註", "劣化", "異常", "建議", "原因", "維修")


class RowEditDialog(QDialog):
    """編輯既有列或新增/複製列的所有欄位（支援多行缺失敘述與 Ctrl+Enter 快速套用）。"""

    def __init__(
        self,
        columns: list[tuple[int, str, str]],  # [(col_idx, header_title, initial_text), ...]
        far: int,
        near: int,
        title: str = "編輯列內容",
        ok_text: str = "套用變更",
        subtitle: str = "",
        parent=None,
    ):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumSize(520, 440)
        self.resize(560, min(640, 170 + len(columns) * 44))
        self._far = far
        self._near = near
        self._widgets: dict[int, QLineEdit | QPlainTextEdit] = {}
        self._result: dict[int, str] | None = None
        self._build(columns, ok_text, subtitle)

    def _build(self, columns: list[tuple[int, str, str]], ok_text: str, subtitle: str):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(10)

        if subtitle:
            sub = QLabel(subtitle)
            sub.setWordWrap(True)
            sub.setStyleSheet(f"color: {COLOR_TEXT_MUTED}; font-size: 12px;")
            lay.addWidget(sub)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)

        body = QWidget()
        form = QFormLayout(body)
        form.setContentsMargins(2, 4, 10, 4)
        form.setLabelAlignment(Qt.AlignRight | Qt.AlignTop)
        form.setSpacing(8)

        first_focus = None
        for c, head, val in columns:
            letter = get_column_letter(c)
            if c == self._far:
                lbl = QLabel(f"★{letter} 遠照" + (f" ({head})" if head and head != "遠照" else ""))
                lbl.setStyleSheet(f"color: {COLOR_ACCENT}; font-weight: 700; padding-top: 4px;")
            elif c == self._near:
                lbl = QLabel(f"★{letter} 近照" + (f" ({head})" if head and head != "近照" else ""))
                lbl.setStyleSheet(f"color: {COLOR_SUCCESS}; font-weight: 700; padding-top: 4px;")
            else:
                lbl = QLabel(f"{letter} {head}" if head else f"欄位 {letter}")
                lbl.setStyleSheet("font-weight: 600; color: #334155; padding-top: 4px;")

            is_multiline = (
                c not in (self._far, self._near)
                and (any(k in head for k in _MULTILINE_KEYWORDS) or "\n" in val or len(val) >= 28)
            )
            if is_multiline:
                w = QPlainTextEdit(val)
                w.setTabChangesFocus(True)
                w.setFixedHeight(68)
                w.setStyleSheet(
                    "QPlainTextEdit { background: #FFFFFF; border: 1px solid #DCE2EA; "
                    "border-radius: 6px; padding: 5px 8px; }"
                    "QPlainTextEdit:focus { border-color: #2563EB; }"
                )
            else:
                w = QLineEdit(val)

            self._widgets[c] = w
            form.addRow(lbl, w)

            # 預設聚焦在「缺失敘述」等核心欄位，方便直接開打
            if first_focus is None and any(k in head for k in ("缺失", "敘述", "說明")):
                first_focus = w

        scroll.setWidget(body)
        lay.addWidget(scroll, 1)

        tip = QLabel("提示：按 Tab 切換欄位，Ctrl+Enter 快速確認；留空會清除該儲存格內容。")
        tip.setStyleSheet(f"color: {COLOR_TEXT_MUTED}; font-size: 12px;")
        lay.addWidget(tip)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        ok_btn = buttons.button(QDialogButtonBox.Ok)
        ok_btn.setText(ok_text)
        ok_btn.setProperty("variant", "primary")
        buttons.button(QDialogButtonBox.Cancel).setText("取消")
        buttons.accepted.connect(self._on_accept)
        buttons.rejected.connect(self.reject)
        lay.addWidget(buttons)

        QShortcut(QKeySequence("Ctrl+Return"), self, activated=self._on_accept)
        QShortcut(QKeySequence("Ctrl+Enter"), self, activated=self._on_accept)

        if first_focus is not None:
            first_focus.setFocus()

    def _on_accept(self):
        out: dict[int, str] = {}
        for c, w in self._widgets.items():
            out[c] = w.toPlainText() if isinstance(w, QPlainTextEdit) else w.text()
        self._result = out
        self.accept()

    def values(self) -> dict[int, str] | None:
        return self._result


class SettingsDialog(QDialog):
    """集中管理欄位鎖定、連號規則與備份/自動存檔偏好，保持主工具列乾淨不擁擠。"""

    def __init__(self, current_values: dict, parent=None):
        super().__init__(parent)
        self.setWindowTitle("欄位鎖定與偏好設定")
        self.setMinimumWidth(420)
        self._result = None
        self._build(current_values)

    def _build(self, v: dict):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 16, 16, 16)
        lay.setSpacing(12)

        # 區塊 1：Excel 欄位鎖定
        g_col = QGroupBox("Excel 欄位鎖定與連號規則")
        form = QFormLayout(g_col)
        form.setLabelAlignment(Qt.AlignRight)
        form.setSpacing(10)

        self.header_spin = QSpinBox()
        self.header_spin.setRange(1, 50)
        self.header_spin.setMaximumWidth(110)
        self.header_spin.setValue(int(v.get("header_row", 1)))
        form.addRow("標題列號：", self.header_spin)

        col_row = QHBoxLayout()
        col_row.setSpacing(8)
        self.far_edit = QLineEdit(str(v.get("far_col", "I")))
        self.far_edit.setMaximumWidth(72)
        self.far_edit.setPlaceholderText("例：I")
        self.near_edit = QLineEdit(str(v.get("near_col", "J")))
        self.near_edit.setMaximumWidth(72)
        self.near_edit.setPlaceholderText("例：J")
        col_row.addWidget(QLabel("遠照"))
        col_row.addWidget(self.far_edit)
        col_row.addSpacing(8)
        col_row.addWidget(QLabel("近照"))
        col_row.addWidget(self.near_edit)
        col_row.addStretch(1)
        form.addRow("鎖定欄位：", col_row)

        self.offset_spin = QSpinBox()
        self.offset_spin.setRange(-20, 20)
        self.offset_spin.setMaximumWidth(110)
        self.offset_spin.setValue(int(v.get("offset", 1)))
        if self.offset_spin.value() > 0:
            self.offset_spin.setPrefix("+")
        self.offset_spin.valueChanged.connect(
            lambda val: self.offset_spin.setPrefix("+" if val > 0 else "")
        )
        form.addRow("近照連號差：", self.offset_spin)

        self.show_cols_edit = QLineEdit(str(v.get("show_cols", "")))
        self.show_cols_edit.setPlaceholderText("留空 = 顯示全部，例：A:F, I, J")
        form.addRow("表格顯示欄位：", self.show_cols_edit)

        hint = QLabel("提示：也可以直接在下方 Excel 表格的欄名上「按右鍵」快速鎖定遠照或近照欄。")
        hint.setWordWrap(True)
        hint.setStyleSheet(f"color: {COLOR_TEXT_MUTED}; font-size: 12px;")
        form.addRow("", hint)
        lay.addWidget(g_col)

        # 區塊 2：工作流程與存檔
        g_opt = QGroupBox("工作流程與存檔選項")
        opt_lay = QVBoxLayout(g_opt)
        opt_lay.setSpacing(8)

        self.chk_next_row = QCheckBox("填入後自動跳到 Excel 下一列")
        self.chk_next_row.setChecked(bool(v.get("auto_next_row", True)))
        opt_lay.addWidget(self.chk_next_row)

        self.chk_next_img = QCheckBox("填入後自動跳下一張照片（缺失時會自動跳過近照）")
        self.chk_next_img.setChecked(bool(v.get("auto_next_img", True)))
        opt_lay.addWidget(self.chk_next_img)

        self.chk_backup = QCheckBox("每次開啟後，第一次儲存前先備份原檔（強烈建議）")
        self.chk_backup.setChecked(bool(v.get("backup", True)))
        opt_lay.addWidget(self.chk_backup)

        self.chk_autosave = QCheckBox("每次填入或編輯後自動存檔（不需手動按 Ctrl+S）")
        self.chk_autosave.setChecked(bool(v.get("autosave", False)))
        opt_lay.addWidget(self.chk_autosave)

        lay.addWidget(g_opt)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("套用設定")
        buttons.button(QDialogButtonBox.Ok).setProperty("variant", "primary")
        buttons.button(QDialogButtonBox.Cancel).setText("取消")
        buttons.accepted.connect(self._on_accept)
        buttons.rejected.connect(self.reject)
        lay.addWidget(buttons)

    def _on_accept(self):
        far_str = self.far_edit.text().strip().upper()
        near_str = self.near_edit.text().strip().upper()
        show_str = self.show_cols_edit.text().strip()
        try:
            col_index(far_str)
            col_index(near_str)
            parse_columns(show_str)
        except Exception:
            QMessageBox.warning(
                self,
                APP_TITLE,
                "欄位格式錯誤。\n遠照與近照請填入欄位字母（例如 I、J）；\n顯示欄位可留空或填 A:F, I, J。",
            )
            return
        self._result = {
            "header_row": self.header_spin.value(),
            "far_col": far_str,
            "near_col": near_str,
            "offset": self.offset_spin.value(),
            "show_cols": show_str,
            "auto_next_row": self.chk_next_row.isChecked(),
            "auto_next_img": self.chk_next_img.isChecked(),
            "backup": self.chk_backup.isChecked(),
            "autosave": self.chk_autosave.isChecked(),
        }
        self.accept()

    def values(self) -> dict | None:
        return self._result


class HelpDialog(QDialog):
    """快捷鍵說明視窗。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("快捷鍵說明")
        self.setMinimumSize(490, 580)
        self._build()

    def _build(self):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 16, 16, 14)
        lay.setSpacing(10)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)

        body = QWidget()
        grid = QGridLayout(body)
        grid.setContentsMargins(4, 4, 8, 4)
        grid.setHorizontalSpacing(16)
        grid.setVerticalSpacing(6)
        grid.setColumnStretch(1, 1)

        row = 0
        for key, desc in SHORTCUTS:
            if not desc:
                sec = QLabel(key)
                sec.setStyleSheet(
                    f"font-size: 13px; font-weight: 700; color: {COLOR_ACCENT};"
                    "padding-top: 8px; padding-bottom: 2px;"
                )
                grid.addWidget(sec, row, 0, 1, 2)
            else:
                k_lbl = QLabel(key)
                k_lbl.setStyleSheet(
                    "background-color: #F1F5F9; border: 1px solid #CBD5E1; border-radius: 4px;"
                    "padding: 2px 8px; font-weight: 600; color: #0F172A;"
                )
                k_lbl.setAlignment(Qt.AlignCenter)
                d_lbl = QLabel(desc)
                d_lbl.setWordWrap(True)
                grid.addWidget(k_lbl, row, 0, Qt.AlignLeft)
                grid.addWidget(d_lbl, row, 1)
            row += 1

        scroll.setWidget(body)
        lay.addWidget(scroll, 1)

        note = QLabel("※ 游標位於輸入框或表格編輯中時，單鍵快捷鍵會自動暫停；按 Esc 取消編輯或回到檔案清單。")
        note.setWordWrap(True)
        note.setStyleSheet(f"color: {COLOR_TEXT_MUTED}; font-size: 12px;")
        lay.addWidget(note)

        foot = QHBoxLayout()
        foot.addStretch(1)
        close_btn = QPushButton("關閉")
        close_btn.setProperty("variant", "primary")
        close_btn.clicked.connect(self.accept)
        foot.addWidget(close_btn)
        lay.addLayout(foot)
