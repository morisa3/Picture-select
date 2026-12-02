# -*- coding: utf-8 -*-
"""右側精簡操作區：目前列與鎖定欄、無重複的缺失敘述、動態預覽填入按鈕、流程開關。"""
from __future__ import annotations

import html

from openpyxl.utils import get_column_letter
from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QCheckBox,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QSizePolicy,
    QTextBrowser,
    QVBoxLayout,
)

from .config import COLOR_ACCENT, COLOR_SUCCESS, COLOR_TEXT, COLOR_TEXT_MUTED


class _ActionCardButton(QPushButton):
    """兩行式主操作按鈕：第一行標題 + 快捷鍵標籤，第二行即時顯示將寫入的檔名預覽。"""

    def __init__(self, obj_name: str, title: str, key_hint: str, parent=None):
        super().__init__(parent)
        self.setObjectName(obj_name)
        self.setCursor(Qt.PointingHandCursor)
        self.setFocusPolicy(Qt.NoFocus)
        self.setMinimumHeight(50)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(11, 6, 11, 6)
        lay.setSpacing(1)

        top = QHBoxLayout()
        top.setContentsMargins(0, 0, 0, 0)
        top.setSpacing(6)

        self.title_lbl = QLabel(title)
        self.title_lbl.setStyleSheet("color: #FFFFFF; font-size: 13px; font-weight: 700; background: transparent;")
        self.title_lbl.setAttribute(Qt.WA_TransparentForMouseEvents)
        top.addWidget(self.title_lbl, 1)

        self.key_lbl = QLabel(key_hint)
        self.key_lbl.setStyleSheet(
            "color: #FFFFFF; background-color: rgba(255, 255, 255, 0.22);"
            "border-radius: 4px; padding: 1px 6px; font-size: 11px; font-weight: 700;"
        )
        self.key_lbl.setAttribute(Qt.WA_TransparentForMouseEvents)
        top.addWidget(self.key_lbl)
        lay.addLayout(top)

        self.sub_lbl = QLabel("—")
        self.sub_lbl.setStyleSheet("color: rgba(255, 255, 255, 0.90); font-size: 11px; background: transparent;")
        self.sub_lbl.setAttribute(Qt.WA_TransparentForMouseEvents)
        lay.addWidget(self.sub_lbl)

    def sizeHint(self):
        sh = self.layout().sizeHint()
        sh.setHeight(max(sh.height(), 50))
        return sh

    def minimumSizeHint(self):
        sh = self.layout().minimumSize()
        sh.setHeight(max(sh.height(), 50))
        return sh

    def set_subtitle(self, text: str, warn: bool = False):
        self.sub_lbl.setText(text)
        color = "#FEF08A" if warn else "rgba(255, 255, 255, 0.92)"
        weight = "600" if warn else "400"
        self.sub_lbl.setStyleSheet(f"color: {color}; font-size: 11px; font-weight: {weight}; background: transparent;")


class _SlotCard(QFrame):
    """精簡欄位狀態卡（遠照 / 近照）。"""

    def __init__(self, title: str, accent_color: str, parent=None):
        super().__init__(parent)
        self.setObjectName("SlotCard")
        self._accent = accent_color
        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 4, 8, 5)
        lay.setSpacing(0)

        self.title_lbl = QLabel(title)
        self.title_lbl.setStyleSheet(f"color: {COLOR_TEXT_MUTED}; font-size: 11px; font-weight: 600;")
        lay.addWidget(self.title_lbl)

        self.val_lbl = QLabel("待填")
        self.val_lbl.setStyleSheet(f"color: #94A3B8; font-size: 13px; font-weight: 600;")
        lay.addWidget(self.val_lbl)

    def set_title(self, title: str):
        self.title_lbl.setText(title)

    def set_value(self, value: str):
        if value:
            self.val_lbl.setText(value)
            self.val_lbl.setToolTip(value)
            self.val_lbl.setStyleSheet(f"color: {self._accent}; font-size: 13px; font-weight: 700;")
        else:
            self.val_lbl.setText("待填")
            self.val_lbl.setToolTip("")
            self.val_lbl.setStyleSheet("color: #94A3B8; font-size: 12px; font-weight: 500;")


class OpsPanel(QFrame):
    defect_clicked = Signal()
    good_clicked = Signal()
    far_clicked = Signal()
    near_clicked = Signal()
    seq_clicked = Signal()
    clear_clicked = Signal()
    prev_row_clicked = Signal()
    next_row_clicked = Signal()
    next_empty_clicked = Signal()
    undo_clicked = Signal()
    auto_next_row_toggled = Signal(bool)
    auto_next_img_toggled = Signal(bool)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("PanelCard")
        self.setMinimumWidth(275)
        self._build()

    def _build(self):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(9, 8, 9, 8)
        lay.setSpacing(6)

        # 1. 列標題與快速跳列
        row_head = QHBoxLayout()
        row_head.setSpacing(5)

        self.row_label = QLabel("未選取列")
        self.row_label.setStyleSheet("font-size: 16px; font-weight: 700; color: #0F172A;")
        row_head.addWidget(self.row_label)

        self.status_pill = QLabel("未填")
        self.status_pill.setObjectName("StatusPillEmpty")
        row_head.addWidget(self.status_pill)

        row_head.addStretch(1)

        def nav_btn(text, tip, slot, width=None):
            b = QPushButton(text)
            b.setProperty("variant", "subtle")
            b.setToolTip(tip)
            b.setFocusPolicy(Qt.NoFocus)
            if width:
                b.setFixedWidth(width)
            b.clicked.connect(slot)
            row_head.addWidget(b)
            return b

        nav_btn("◀", "上一列 (W)", self.prev_row_clicked.emit, 30)
        nav_btn("▶", "下一列 (S)", self.next_row_clicked.emit, 30)
        nav_btn("未填", "跳到下一個未填列 (U)", self.next_empty_clicked.emit)
        lay.addLayout(row_head)

        # 2. 鎖定欄位目前內容（遠照 / 近照並排，不與下方敘述重複）
        slots = QHBoxLayout()
        slots.setSpacing(6)
        self.far_slot = _SlotCard("遠照 (I)", COLOR_ACCENT)
        self.near_slot = _SlotCard("近照 (J)", COLOR_SUCCESS)
        slots.addWidget(self.far_slot, 1)
        slots.addWidget(self.near_slot, 1)
        lay.addLayout(slots)

        # 3. 本列缺失敘述與其他欄位（自動換行不截字，排除遠照/近照以避免重複）
        detail_lbl = QLabel("本列內容與缺失敘述")
        detail_lbl.setObjectName("MutedLabel")
        detail_lbl.setStyleSheet("font-size: 12px; font-weight: 600; color: #475569; margin-top: 2px;")
        lay.addWidget(detail_lbl)

        self.detail_view = QTextBrowser()
        self.detail_view.setObjectName("DetailView")
        self.detail_view.setOpenExternalLinks(False)
        self.detail_view.setFocusPolicy(Qt.NoFocus)
        self.detail_view.setMinimumHeight(80)
        self.detail_view.setHtml('<span style="color:#94A3B8;">開啟 Excel 並點選資料列後顯示內容</span>')
        lay.addWidget(self.detail_view, 1)

        # 4. 填入主動作（含動態檔名預覽，省去獨立「將填入」重複區塊）
        self.defect_btn = _ActionCardButton("DefectCardBtn", "缺失：遠照 + 連號近照", "Space")
        self.defect_btn.clicked.connect(self.defect_clicked)
        lay.addWidget(self.defect_btn)

        self.good_btn = _ActionCardButton("GoodCardBtn", "良好 / 無法檢測：只填遠照", "G")
        self.good_btn.clicked.connect(self.good_clicked)
        lay.addWidget(self.good_btn)

        # 5. 細部手動動作（2×2 網格）
        grid = QGridLayout()
        grid.setSpacing(5)

        def make_btn(text, tip, slot, variant="subtle"):
            b = QPushButton(text)
            if variant:
                b.setProperty("variant", variant)
            b.setToolTip(tip)
            b.setFocusPolicy(Qt.NoFocus)
            b.clicked.connect(slot)
            return b

        self.far_btn = make_btn("填遠照 [F]", "只將目前照片填入遠照欄 (F)", self.far_clicked.emit)
        self.near_btn = make_btn("填近照 [N]", "只將目前照片填入近照欄 (N)", self.near_clicked.emit)
        self.seq_btn = make_btn("填入連號 [L]", "依遠照欄（或目前照片）± 連號差填入隔壁近照欄 (L)", self.seq_clicked.emit)
        self.clear_btn = make_btn("清除本列 [Del]", "清除本列遠照與近照 (Delete)", self.clear_clicked.emit, variant="danger")

        grid.addWidget(self.far_btn, 0, 0)
        grid.addWidget(self.near_btn, 0, 1)
        grid.addWidget(self.seq_btn, 1, 0)
        grid.addWidget(self.clear_btn, 1, 1)
        lay.addLayout(grid)

        self.undo_btn = make_btn("↩ 復原上一步 [Ctrl+Z]", "復原剛才的寫入或清除動作 (Ctrl+Z)", self.undo_clicked.emit)
        self.undo_btn.setEnabled(False)
        lay.addWidget(self.undo_btn)

        # 6. 精簡單列流程開關（首次備份 / 自動存檔收進上方「設定」）
        opt_row = QHBoxLayout()
        opt_row.setContentsMargins(2, 2, 2, 0)
        opt_row.setSpacing(10)

        self.chk_next_row = QCheckBox("自動下一列")
        self.chk_next_row.setToolTip("按下缺失或良好/無法檢測填入後，自動跳到 Excel 下一列")
        self.chk_next_row.setFocusPolicy(Qt.NoFocus)
        self.chk_next_row.toggled.connect(self.auto_next_row_toggled)
        opt_row.addWidget(self.chk_next_row)

        self.chk_next_img = QCheckBox("自動下一張")
        self.chk_next_img.setToolTip("填入後自動跳到下一張照片（缺失時會自動跳過近照）")
        self.chk_next_img.setFocusPolicy(Qt.NoFocus)
        self.chk_next_img.toggled.connect(self.auto_next_img_toggled)
        opt_row.addWidget(self.chk_next_img)
        opt_row.addStretch(1)
        lay.addLayout(opt_row)

    # -- 狀態更新 ---------------------------------------------------------
    def set_columns(self, far: int, near: int):
        self.far_slot.set_title(f"遠照 ({get_column_letter(far)})")
        self.near_slot.set_title(f"近照 ({get_column_letter(near)})")

    def set_options(self, auto_next_row: bool, auto_next_img: bool):
        self.chk_next_row.blockSignals(True)
        self.chk_next_row.setChecked(bool(auto_next_row))
        self.chk_next_row.blockSignals(False)
        self.chk_next_img.blockSignals(True)
        self.chk_next_img.setChecked(bool(auto_next_img))
        self.chk_next_img.blockSignals(False)

    def set_undo_enabled(self, enabled: bool):
        self.undo_btn.setEnabled(enabled)

    def show_preview_names(self, cur: str | None, nxt: str | None, found: bool | None):
        if cur is None:
            self.defect_btn.set_subtitle("請先在左側選擇照片")
            self.good_btn.set_subtitle("請先在左側選擇照片")
            return
        self.good_btn.set_subtitle(f"僅填入：{cur}")
        if nxt is None:
            self.defect_btn.set_subtitle(f"{cur}  (檔名無數字，無法自動連號)", warn=True)
        elif found:
            self.defect_btn.set_subtitle(f"{cur}  →  {nxt}")
        else:
            self.defect_btn.set_subtitle(f"{cur}  →  {nxt}（資料夾找不到連號檔）", warn=True)

    def show_row(self, model, r: int | None, far: int, near: int):
        if r is None or model is None or not model.loaded:
            self.row_label.setText("未選取列")
            self._set_status_pill("empty", "待開啟")
            self.far_slot.set_value("")
            self.near_slot.set_value("")
            self.detail_view.setHtml('<span style="color:#94A3B8;">開啟 Excel 並點選資料列後顯示內容</span>')
            return

        self.row_label.setText(f"第 {r} 列")
        f_val = model.text(r, far)
        n_val = model.text(r, near)
        self.far_slot.set_value(f_val)
        self.near_slot.set_value(n_val)

        if f_val and n_val:
            self._set_status_pill("both", "已填遠+近")
        elif f_val or n_val:
            self._set_status_pill("far", "已填單張")
        else:
            self._set_status_pill("empty", "未填")

        # 僅列出非鎖定且有內容的欄位，避免與上方遠照/近照卡重複
        primary_keys = ("缺失", "敘述", "說明", "劣化", "異常")
        featured = []
        others = []
        for c in range(1, model.max_col + 1):
            if c in (far, near):
                continue
            val = model.text(r, c)
            if not val:
                continue
            head = model.header(c) or get_column_letter(c)
            letter = get_column_letter(c)
            if any(k in head for k in primary_keys) or len(val) >= 16:
                featured.append((letter, head, val))
            else:
                others.append((letter, head, val))

        blocks = []
        for letter, head, val in featured:
            safe_head = html.escape(f"{letter} {head}")
            safe_val = html.escape(val).replace("\n", "<br>")
            blocks.append(
                f'<div style="margin-bottom:6px; padding:6px 8px; background:#FFFFFF; '
                f'border-left:3px solid {COLOR_ACCENT}; border-radius:4px;">'
                f'<div style="font-size:11px; color:{COLOR_TEXT_MUTED}; font-weight:600;">{safe_head}</div>'
                f'<div style="font-size:13px; color:{COLOR_TEXT}; font-weight:600; margin-top:2px; line-height:1.4;">{safe_val}</div>'
                f'</div>'
            )

        if others:
            chips = []
            for _letter, head, val in others:
                safe_head = html.escape(head)
                safe_val = html.escape(val)
                chips.append(
                    f'<span style="color:{COLOR_TEXT_MUTED}; font-size:12px;">{safe_head}：</span>'
                    f'<span style="color:{COLOR_TEXT}; font-size:12px; font-weight:600;">{safe_val}</span>'
                )
            blocks.append(
                '<div style="line-height:1.65; padding:2px 2px;">'
                + '&nbsp;&nbsp;<span style="color:#CBD5E1;">|</span>&nbsp;&nbsp;'.join(chips)
                + "</div>"
            )

        if not blocks:
            self.detail_view.setHtml('<span style="color:#94A3B8;">此列無其他文字內容</span>')
        else:
            self.detail_view.setHtml("".join(blocks))

    def _set_status_pill(self, kind: str, text: str):
        obj = {
            "both": "StatusPillBoth",
            "far": "StatusPillFar",
            "empty": "StatusPillEmpty",
        }.get(kind, "StatusPillEmpty")
        self.status_pill.setObjectName(obj)
        self.status_pill.setText(text)
        self.status_pill.style().unpolish(self.status_pill)
        self.status_pill.style().polish(self.status_pill)
