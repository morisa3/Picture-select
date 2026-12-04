# -*- coding: utf-8 -*-
"""左側檔案瀏覽元件：上一層、返回紀錄、路徑列、檔名篩選、日期區分／多筆日期鎖定與照片屏蔽。"""
from __future__ import annotations

from collections import Counter
import datetime
import os
import re

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtGui import QColor, QFont, QIcon, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QPushButton,
    QStyle,
    QVBoxLayout,
)

from .config import COLOR_ACCENT, COLOR_TEXT, COLOR_TEXT_MUTED, COLOR_USED_FILE, IMAGE_EXTS, IS_WIN
from .utils import list_drives, natural_key, photo_date_str, stem

_DATE_INPUT_RE = re.compile(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})")


def _parse_manual_dates(text: str) -> list[str]:
    """解析使用者輸入的一或多筆日期（支援換行、逗號、空白與 YYYY-MM-DD / YYYY/M/D）。"""
    out = []
    seen = set()
    for m in _DATE_INPUT_RE.finditer(text or ""):
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            ds = datetime.date(y, mo, d).strftime("%Y-%m-%d")
        except ValueError:
            continue
        if ds not in seen:
            seen.add(ds)
            out.append(ds)
    return sorted(out, reverse=True)


def _make_photo_icon(state: str) -> QIcon:
    """繪製乾淨的小圖示（unused / used / hidden），避免字型缺字或 emoji 跑版。"""
    pm = QPixmap(16, 16)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    if state == "used":
        p.setBrush(QColor("#059669"))
        p.setPen(Qt.NoPen)
        p.drawEllipse(1, 1, 14, 14)
        pen = QPen(QColor("#FFFFFF"), 1.8, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
        p.setPen(pen)
        p.drawLine(4, 8, 7, 11)
        p.drawLine(7, 11, 12, 5)
    elif state == "hidden":
        p.setBrush(QColor("#E2E8F0"))
        p.setPen(QPen(QColor("#94A3B8"), 1.2))
        p.drawEllipse(1, 1, 14, 14)
        p.setPen(QPen(QColor("#64748B"), 1.6, Qt.SolidLine, Qt.RoundCap))
        p.drawLine(4, 12, 12, 4)
    else:
        p.setBrush(QColor("#EFF6FF"))
        p.setPen(QPen(QColor("#94A3B8"), 1.2))
        p.drawRoundedRect(2, 3, 12, 10, 2, 2)
        p.setBrush(QColor("#94A3B8"))
        p.setPen(Qt.NoPen)
        p.drawEllipse(5, 5, 2.5, 2.5)
        p.setPen(QPen(QColor("#64748B"), 1.2))
        p.drawLine(3, 11, 7, 8)
        p.drawLine(7, 8, 9, 10)
        p.drawLine(9, 10, 11, 8)
        p.drawLine(11, 8, 13, 11)
    p.end()
    return QIcon(pm)


class _StayOpenMenu(QMenu):
    """點擊可勾選項目時不關閉選單，方便一次勾選／取消多個日期。"""

    def mouseReleaseEvent(self, event):
        action = self.activeAction()
        if action and action.isEnabled() and action.isCheckable():
            action.trigger()
            return
        super().mouseReleaseEvent(event)


class FileBrowser(QFrame):
    image_changed = Signal(object, str)  # (path or None, message)
    status_message = Signal(str, bool)   # (message, is_error)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("PanelCard")
        self.cwd = None                # 目前資料夾；"" 代表磁碟清單 (Windows)
        self.history = []              # 瀏覽歷史，支援返回上一個位置
        self.entries = []              # [(kind, path)] kind in ("up", "dir", "img")
        self._all_dirs: list[str] = []
        self._all_images: list[str] = []
        self._image_dates: dict[str, str] = {}   # {path: "YYYY-MM-DD"}
        self._date_counts: list[tuple[str, int]] = []  # [("YYYY-MM-DD", count), ...] 新到舊
        self._selected_dates: set[str] | None = None   # None = 全部日期
        self._date_locked = False                      # True = 切換資料夾與重啟時保留所選日期（支援多筆）
        self._hide_used = False
        self._show_hidden = False
        self._hidden_by_folder: dict[str, set[str]] = {}  # {norm_folder: {basename, ...}}

        self.images = []               # 篩選／屏蔽後顯示中的圖片 (完整路徑)
        self.index = -1                # 目前圖片索引
        self._img_offset = 0
        self.used = {}                 # {stem: ["第2列遠", ...]}

        self._icon_unused = _make_photo_icon("unused")
        self._icon_used = _make_photo_icon("used")
        self._icon_hidden = _make_photo_icon("hidden")
        self._icon_dir = self.style().standardIcon(QStyle.SP_DirIcon)
        self._icon_up = self.style().standardIcon(QStyle.SP_FileDialogToParent)
        self._icon_drive = self.style().standardIcon(QStyle.SP_DriveHDIcon)

        self._build()

    def _build(self):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(6)

        # 1. 導覽按鈕列
        nav = QHBoxLayout()
        nav.setSpacing(4)

        self.up_btn = QPushButton("上一層")
        self.up_btn.setIcon(self._icon_up)
        self.up_btn.setProperty("variant", "subtle")
        self.up_btn.setToolTip("返回上一層資料夾 (Backspace / Alt+↑)")
        self.up_btn.setFocusPolicy(Qt.NoFocus)
        self.up_btn.clicked.connect(self.go_up)
        nav.addWidget(self.up_btn)

        self.back_btn = QPushButton("←")
        self.back_btn.setProperty("variant", "subtle")
        self.back_btn.setToolTip("返回上一個瀏覽位置 (Alt+←)")
        self.back_btn.setFixedWidth(32)
        self.back_btn.setEnabled(False)
        self.back_btn.setFocusPolicy(Qt.NoFocus)
        self.back_btn.clicked.connect(self.go_back)
        nav.addWidget(self.back_btn)

        self.choose_btn = QPushButton("資料夾")
        self.choose_btn.setIcon(self._icon_dir)
        self.choose_btn.setProperty("variant", "subtle")
        self.choose_btn.setToolTip("選擇照片資料夾")
        self.choose_btn.setFocusPolicy(Qt.NoFocus)
        self.choose_btn.clicked.connect(self.choose_folder)
        nav.addWidget(self.choose_btn, 1)

        self.refresh_btn = QPushButton()
        self.refresh_btn.setIcon(self.style().standardIcon(QStyle.SP_BrowserReload))
        self.refresh_btn.setProperty("variant", "icon")
        self.refresh_btn.setToolTip("重新整理資料夾 (F5)")
        self.refresh_btn.setFixedWidth(30)
        self.refresh_btn.setFocusPolicy(Qt.NoFocus)
        self.refresh_btn.clicked.connect(lambda: self.refresh(keep=True))
        nav.addWidget(self.refresh_btn)

        lay.addLayout(nav)

        # 2. 路徑列
        self.path_edit = QLineEdit()
        self.path_edit.setPlaceholderText("貼上資料夾路徑後按 Enter…")
        self.path_edit.setToolTip("目前位置（按 Ctrl+L 聚焦，可貼上路徑後按 Enter 切換）")
        self.path_edit.returnPressed.connect(self._on_path_entered)
        lay.addWidget(self.path_edit)

        # 3. 檔名篩選列
        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("篩選檔名… (Ctrl+F)")
        self.filter_edit.setClearButtonEnabled(True)
        self.filter_edit.textChanged.connect(lambda _: self._rebuild_list(keep=True))
        self.filter_edit.returnPressed.connect(self.focus_list)
        lay.addWidget(self.filter_edit)

        # 4. 日期區分篩選列（快速單選下拉 + 多選日期勾選）
        date_row = QHBoxLayout()
        date_row.setSpacing(4)

        self.date_combo = QComboBox()
        self.date_combo.setToolTip("依照片拍攝日期（無 EXIF 則依檔案修改日期）篩選照片")
        self.date_combo.setFocusPolicy(Qt.NoFocus)
        self.date_combo.activated.connect(self._on_date_combo_activated)
        date_row.addWidget(self.date_combo, 1)

        self.date_multi_btn = QPushButton("多選")
        self.date_multi_btn.setProperty("variant", "subtle")
        self.date_multi_btn.setToolTip("勾選多個日期、手動加入日期或鎖定跨資料夾篩選")
        self.date_multi_btn.setFocusPolicy(Qt.NoFocus)
        self.date_multi_btn.clicked.connect(self._open_multi_date_menu)
        date_row.addWidget(self.date_multi_btn)

        lay.addLayout(date_row)

        # 5. 鎖定日期與屏蔽控制列
        mask_row = QHBoxLayout()
        mask_row.setContentsMargins(2, 0, 2, 0)
        mask_row.setSpacing(8)

        self.chk_lock_date = QCheckBox("鎖定日期")
        self.chk_lock_date.setToolTip("鎖定目前選擇的一筆或多筆日期，切換資料夾與下次開啟都自動保留")
        self.chk_lock_date.setFocusPolicy(Qt.NoFocus)
        self.chk_lock_date.toggled.connect(self._on_lock_date_toggled)
        mask_row.addWidget(self.chk_lock_date)

        self.chk_hide_used = QCheckBox("隱藏已用")
        self.chk_hide_used.setToolTip("屏蔽已填入 Excel 的照片，只看尚未使用的照片")
        self.chk_hide_used.setFocusPolicy(Qt.NoFocus)
        self.chk_hide_used.toggled.connect(self._on_hide_used_toggled)
        mask_row.addWidget(self.chk_hide_used)

        mask_row.addStretch(1)

        self.hidden_btn = QPushButton("已屏蔽 0 ▾")
        self.hidden_btn.setProperty("variant", "seg")
        self.hidden_btn.setToolTip("管理手動屏蔽的照片（按 H 或右鍵可屏蔽不需要看的照片，不會刪檔）")
        self.hidden_btn.setFocusPolicy(Qt.NoFocus)
        self.hidden_btn.clicked.connect(self._open_hidden_menu)
        self.hidden_btn.hide()
        mask_row.addWidget(self.hidden_btn)

        lay.addLayout(mask_row)

        # 6. 檔案清單
        self.list_widget = QListWidget()
        self.list_widget.setObjectName("FileList")
        self.list_widget.setIconSize(QSize(16, 16))
        self.list_widget.setUniformItemSizes(True)
        self.list_widget.setTextElideMode(Qt.ElideMiddle)
        self.list_widget.setContextMenuPolicy(Qt.CustomContextMenu)
        self.list_widget.customContextMenuRequested.connect(self._on_list_context_menu)
        self.list_widget.currentRowChanged.connect(self._on_row_changed)
        self.list_widget.itemActivated.connect(self._on_item_activated)
        lay.addWidget(self.list_widget, 1)

        # 7. 精簡底部統計列
        self.count_label = QLabel("")
        self.count_label.setObjectName("MutedLabel")
        self.count_label.setContentsMargins(4, 2, 4, 0)
        lay.addWidget(self.count_label)

    # -- 屏蔽與鎖定日期存取（可跨次開啟記憶） -----------------------------
    def _folder_key(self) -> str:
        return os.path.normcase(os.path.abspath(self.cwd)) if self.cwd else ""

    def _current_hidden_set(self) -> set[str]:
        k = self._folder_key()
        return self._hidden_by_folder.get(k, set()) if k else set()

    def set_hidden_map(self, data: dict):
        self._hidden_by_folder = {}
        if isinstance(data, dict):
            for folder, names in data.items():
                if isinstance(names, list) and names:
                    key = os.path.normcase(os.path.abspath(folder))
                    self._hidden_by_folder[key] = {str(n) for n in names}

    def get_hidden_map(self) -> dict[str, list[str]]:
        return {k: sorted(v) for k, v in self._hidden_by_folder.items() if v}

    def set_locked_dates(self, locked: bool, dates: list[str] | set[str] | None):
        cleaned = {str(d).strip() for d in (dates or []) if str(d).strip()}
        if locked and cleaned:
            self._date_locked = True
            self._selected_dates = cleaned
        else:
            self._date_locked = False
            self._selected_dates = None
        self._sync_lock_checkbox()
        self._sync_date_combo()
        if self.cwd is not None:
            self._rebuild_list(keep=True)

    def get_locked_dates(self) -> tuple[bool, list[str]]:
        if self._date_locked and self._selected_dates:
            return True, sorted(self._selected_dates, reverse=True)
        return False, []

    def _sync_lock_checkbox(self):
        self.chk_lock_date.blockSignals(True)
        self.chk_lock_date.setChecked(self._date_locked)
        self.chk_lock_date.blockSignals(False)
        if self._date_locked and self._selected_dates:
            self.chk_lock_date.setStyleSheet(f"color: {COLOR_ACCENT}; font-weight: 700; font-size: 12px;")
            self.date_combo.setStyleSheet(
                f"QComboBox {{ background-color: #EFF6FF; border: 1px solid #93C5FD; "
                f"color: {COLOR_ACCENT}; font-weight: 600; }}"
            )
            dates_str = "、".join(sorted(self._selected_dates, reverse=True))
            self.date_combo.setToolTip(f"已鎖定日期（跨資料夾保留）：{dates_str}")
        else:
            self.chk_lock_date.setStyleSheet("")
            self.date_combo.setStyleSheet("")
            self.date_combo.setToolTip("依照片拍攝日期（無 EXIF 則依檔案修改日期）篩選照片")

    # -- 焦點輔助 ---------------------------------------------------------
    def focus_list(self):
        self.list_widget.setFocus()

    def focus_filter(self):
        self.filter_edit.setFocus()
        self.filter_edit.selectAll()

    def focus_path(self):
        self.path_edit.setFocus()
        self.path_edit.selectAll()

    # -- 資料夾導覽 -------------------------------------------------------
    def _on_path_entered(self):
        raw = self.path_edit.text().strip().strip('"').strip("'")
        if raw == "此電腦" and IS_WIN:
            self.open_folder("")
        else:
            self.open_folder(raw)
        self.focus_list()

    def choose_folder(self):
        start = self.cwd if (self.cwd and os.path.isdir(self.cwd)) else os.path.expanduser("~")
        d = QFileDialog.getExistingDirectory(self, "選擇照片資料夾", start)
        if d:
            self.open_folder(d)

    def open_folder(self, path, select=None, record_history=True):
        if path != "" and not os.path.isdir(path):
            self.status_message.emit(f"找不到資料夾：{path}", True)
            return
        new = os.path.abspath(path) if path else ""
        if new != self.cwd:
            if record_history and self.cwd is not None:
                self.history.append(self.cwd)
                del self.history[:-30]
                self.back_btn.setEnabled(bool(self.history))
            self.cwd = new
            # 若未勾選「鎖定日期」，切換資料夾時才重設日期篩選；已鎖定則跨資料夾保留！
            if not self._date_locked:
                self._selected_dates = None
            self._show_hidden = False
            self.filter_edit.blockSignals(True)
            self.filter_edit.clear()
            self.filter_edit.blockSignals(False)

        display_path = self.cwd or "此電腦"
        self.path_edit.setText(display_path)
        self.path_edit.setToolTip(display_path)
        self.path_edit.setCursorPosition(len(display_path))
        self.up_btn.setEnabled(self._can_go_up())
        self.refresh(select=select)

    def _can_go_up(self) -> bool:
        if not self.cwd:
            return False
        parent = os.path.dirname(self.cwd)
        if parent == self.cwd:
            return IS_WIN
        return True

    def go_up(self):
        if not self.cwd:
            return
        parent = os.path.dirname(self.cwd)
        if parent == self.cwd:
            if IS_WIN:
                self.open_folder("", select=self.cwd)
            return
        self.open_folder(parent, select=self.cwd)

    def go_back(self):
        if not self.history:
            return
        prev = self.history.pop()
        self.back_btn.setEnabled(bool(self.history))
        self.open_folder(prev, record_history=False)

    def _scan(self):
        if self.cwd == "":
            return list_drives(), [], {}
        dirs, imgs, dates = [], [], {}
        with os.scandir(self.cwd) as it:
            for e in it:
                if e.name.startswith((".", "~$")):
                    continue
                try:
                    if e.is_dir():
                        dirs.append(e.path)
                    elif os.path.splitext(e.name)[1].lower() in IMAGE_EXTS:
                        imgs.append(e.path)
                        dates[e.path] = photo_date_str(e.path, e.stat())
                except OSError:
                    pass
        dirs.sort(key=lambda p: natural_key(os.path.basename(p) or p))
        imgs.sort(key=lambda p: natural_key(os.path.basename(p)))
        return dirs, imgs, dates

    def refresh(self, keep=False, select=None):
        """重新掃描資料夾檔案與日期，並重建清單。"""
        if self.cwd is None:
            return
        try:
            dirs, imgs, dates = self._scan()
        except OSError as exc:
            self.status_message.emit(f"無法讀取資料夾：{exc}", True)
            return

        self._all_dirs = dirs
        self._all_images = imgs
        self._image_dates = dates

        counts = Counter(dates.values())
        self._date_counts = sorted(counts.items(), key=lambda kv: kv[0], reverse=True)
        # 未鎖定日期時才依目前資料夾有效日期收斂；已鎖定時完整保留所鎖日期不丟失
        if self._selected_dates is not None and not self._date_locked:
            valid = {d for d, _ in self._date_counts}
            self._selected_dates = self._selected_dates & valid
            if not self._selected_dates or len(self._selected_dates) == len(valid):
                self._selected_dates = None

        self._sync_lock_checkbox()
        self._sync_date_combo()
        self._rebuild_list(keep=keep, select=select)

    # -- 日期篩選、鎖定與多選選單 -----------------------------------------
    def _all_known_date_counts(self) -> list[tuple[str, int]]:
        """合併本資料夾日期與已鎖定但本資料夾無照片的日期（張數記為 0）。"""
        count_map = dict(self._date_counts)
        if self._selected_dates:
            for d in self._selected_dates:
                count_map.setdefault(d, 0)
        return sorted(count_map.items(), key=lambda kv: kv[0], reverse=True)

    def _sync_date_combo(self):
        cb = self.date_combo
        cb.blockSignals(True)
        cb.clear()
        total = len(self._all_images)
        merged_counts = self._all_known_date_counts()
        count_map = dict(merged_counts)

        if not merged_counts:
            cb.addItem("無日期資料", "all")
            cb.setEnabled(False)
            self.date_multi_btn.setEnabled(True)  # 仍允許手動輸入要鎖定的日期
            cb.blockSignals(False)
            return

        cb.setEnabled(True)
        self.date_multi_btn.setEnabled(True)
        lock_prefix = "🔒 " if self._date_locked else ""

        if self._selected_dates and len(self._selected_dates) > 1:
            sel_cnt = sum(count_map.get(d, 0) for d in self._selected_dates)
            label = f"{lock_prefix}已選 {len(self._selected_dates)} 日 ({sel_cnt})"
            cb.addItem(label, "multi")

        cb.addItem(f"全部日期 ({total})", "all")
        for d, cnt in merged_counts:
            prefix = lock_prefix if (self._date_locked and self._selected_dates and d in self._selected_dates) else ""
            cb.addItem(f"{prefix}{d} ({cnt})", d)

        if self._selected_dates is None:
            idx = cb.findData("all")
        elif len(self._selected_dates) == 1:
            only = next(iter(self._selected_dates))
            idx = cb.findData(only)
        else:
            idx = cb.findData("multi")
        cb.setCurrentIndex(max(0, idx))
        cb.blockSignals(False)

    def _on_lock_date_toggled(self, checked: bool):
        if checked:
            if not self._selected_dates:
                cur_d = self.current_date()
                if cur_d:
                    self._selected_dates = {cur_d}
                elif self._date_counts:
                    self._selected_dates = {self._date_counts[0][0]}
                else:
                    # 目前資料夾尚無照片，請使用者直接輸入要鎖定的日期
                    self.chk_lock_date.blockSignals(True)
                    self.chk_lock_date.setChecked(False)
                    self.chk_lock_date.blockSignals(False)
                    self._prompt_manual_lock_dates()
                    return
            self._date_locked = True
            self._sync_lock_checkbox()
            self._sync_date_combo()
            self._rebuild_list(keep=True)
            dates_str = "、".join(sorted(self._selected_dates, reverse=True))
            self.status_message.emit(f"已鎖定日期：{dates_str}（切換資料夾將自動保留，可點「多選」增減）", False)
        else:
            self._date_locked = False
            self._sync_lock_checkbox()
            self._sync_date_combo()
            self.status_message.emit("已解除日期鎖定（切換資料夾時將恢復顯示全部日期）", False)

    def _prompt_manual_lock_dates(self):
        preset = ", ".join(sorted(self._selected_dates, reverse=True)) if self._selected_dates else ""
        text, ok = QInputDialog.getText(
            self,
            "手動輸入鎖定日期",
            "請輸入要鎖定的日期（可輸入多筆，以逗號或空白分隔）：\n範例：2026-11-29, 2026-11-30",
            text=preset,
        )
        if not ok:
            return
        parsed = _parse_manual_dates(text)
        if not parsed:
            self.status_message.emit("日期格式無法辨識，請輸入如 2026-11-30", True)
            return
        self._selected_dates = set(parsed)
        self._date_locked = True
        self._sync_lock_checkbox()
        self._sync_date_combo()
        self._rebuild_list(keep=True)
        self.status_message.emit(f"已鎖定日期：{'、'.join(parsed)}（跨資料夾保留）", False)

    def _on_date_combo_activated(self, idx: int):
        data = self.date_combo.itemData(idx)
        if data == "all":
            self.show_all_dates()
        elif data == "multi":
            self._open_multi_date_menu()
        elif isinstance(data, str):
            self._selected_dates = {data}
            self._sync_lock_checkbox()
            self._sync_date_combo()
            self._rebuild_list(keep=True)
            lock_txt = "（已鎖定）" if self._date_locked else ""
            self.status_message.emit(f"已篩選日期：{data}{lock_txt}（本資料夾 {len(self.images)} 張）", False)

    def _open_multi_date_menu(self):
        menu = _StayOpenMenu(self)
        merged_counts = self._all_known_date_counts()
        all_dates = {d for d, _ in merged_counts}
        active = set(all_dates) if self._selected_dates is None else set(self._selected_dates)

        act_lock = menu.addAction("鎖定勾選日期（切換資料夾保留）")
        act_lock.setCheckable(True)
        act_lock.setChecked(self._date_locked)

        act_all = menu.addAction(f"顯示全部日期並解除鎖定 ({len(self._all_images)} 張)")
        act_all.triggered.connect(self.show_all_dates)

        act_manual = menu.addAction("手動輸入／編輯鎖定日期…")
        act_manual.triggered.connect(self._prompt_manual_lock_dates)

        cur_d = self.current_date()
        if cur_d:
            act_cur = menu.addAction(f"只選目前照片日期 ({cur_d})")
            act_cur.triggered.connect(lambda: self.only_date(cur_d))

        if merged_counts:
            menu.addSeparator()

        date_actions = {}
        for d, cnt in merged_counts:
            act = menu.addAction(f"{d}   ({cnt} 張)")
            act.setCheckable(True)
            act.setChecked(d in active)
            date_actions[d] = act

        def on_toggle():
            chosen = {d for d, a in date_actions.items() if a.isChecked()}
            if not chosen:
                self._selected_dates = None
                self._date_locked = False
                act_lock.setChecked(False)
            elif not act_lock.isChecked() and chosen == all_dates and len(self._date_counts) == len(all_dates):
                self._selected_dates = None
            else:
                self._selected_dates = chosen
                self._date_locked = act_lock.isChecked()
            self._sync_lock_checkbox()
            self._sync_date_combo()
            self._rebuild_list(keep=True)

        def on_lock_action():
            want_lock = act_lock.isChecked()
            if want_lock:
                chosen = {d for d, a in date_actions.items() if a.isChecked()}
                if not chosen:
                    act_lock.setChecked(False)
                    return
                self._selected_dates = chosen
                self._date_locked = True
            else:
                self._date_locked = False
                chosen = {d for d, a in date_actions.items() if a.isChecked()}
                if chosen == all_dates:
                    self._selected_dates = None
            self._sync_lock_checkbox()
            self._sync_date_combo()
            self._rebuild_list(keep=True)

        act_lock.triggered.connect(lambda _=False: on_lock_action())
        for act in date_actions.values():
            act.triggered.connect(lambda _=False: on_toggle())

        menu.exec(self.date_multi_btn.mapToGlobal(self.date_multi_btn.rect().bottomLeft()))

    def show_all_dates(self):
        self._selected_dates = None
        self._date_locked = False
        self._sync_lock_checkbox()
        self._sync_date_combo()
        self._rebuild_list(keep=True)
        self.status_message.emit("已顯示全部日期並解除日期鎖定", False)

    def only_date(self, date_str: str, lock: bool | None = None):
        if not date_str:
            return
        self._selected_dates = {date_str}
        if lock is not None:
            self._date_locked = bool(lock)
        self._sync_lock_checkbox()
        self._sync_date_combo()
        self._rebuild_list(keep=True)
        lock_txt = "（已跨資料夾鎖定）" if self._date_locked else ""
        self.status_message.emit(f"只顯示 {date_str} 的照片{lock_txt}（本資料夾 {len(self.images)} 張）", False)

    def add_locked_date(self, date_str: str):
        """將指定日期加入鎖定清單（支援累加多筆日期）。"""
        if not date_str:
            return
        if self._selected_dates is None:
            self._selected_dates = {date_str}
        else:
            self._selected_dates.add(date_str)
        self._date_locked = True
        self._sync_lock_checkbox()
        self._sync_date_combo()
        self._rebuild_list(keep=True)
        dates_str = "、".join(sorted(self._selected_dates, reverse=True))
        self.status_message.emit(f"已加入鎖定日期：{dates_str}（切換資料夾保留）", False)

    def exclude_date(self, date_str: str):
        if not date_str:
            return
        merged_dates = {d for d, _ in self._all_known_date_counts()}
        active = set(merged_dates) if self._selected_dates is None else set(self._selected_dates)
        active.discard(date_str)
        if not active:
            self.status_message.emit("無法屏蔽所有日期（至少保留一個日期）", True)
            return
        self._selected_dates = active if (not self._date_locked and active == merged_dates) else active
        self._sync_lock_checkbox()
        self._sync_date_combo()
        self._rebuild_list(keep=True)
        self.status_message.emit(f"已屏蔽 {date_str} 的照片（本資料夾剩餘 {len(self.images)} 張）", False)

    # -- 手動照片屏蔽與隱藏已用 -------------------------------------------
    def _on_hide_used_toggled(self, checked: bool):
        self._hide_used = bool(checked)
        self._rebuild_list(keep=True)

    def _open_hidden_menu(self):
        hidden = self._current_hidden_set()
        menu = QMenu(self)
        act_show = menu.addAction("暫時顯示已屏蔽的照片（灰字刪除線）")
        act_show.setCheckable(True)
        act_show.setChecked(self._show_hidden)
        act_show.triggered.connect(self._toggle_show_hidden)
        menu.addSeparator()
        act_clear = menu.addAction(f"取消本資料夾全部屏蔽 ({len(hidden)} 張)")
        act_clear.triggered.connect(self.unhide_all)
        menu.exec(self.hidden_btn.mapToGlobal(self.hidden_btn.rect().bottomLeft()))

    def _toggle_show_hidden(self, checked: bool):
        self._show_hidden = bool(checked)
        self._rebuild_list(keep=True)

    def hide_current_image(self):
        """屏蔽（或取消屏蔽）目前檢視中的照片，並平順跳到下一張。"""
        p = self.current_path()
        if not p:
            self.status_message.emit("目前沒有可屏蔽的照片", True)
            return
        self.toggle_hide_path(p)

    def toggle_hide_path(self, path: str):
        k = self._folder_key()
        if not k or not path:
            return
        base = os.path.basename(path)
        s = self._hidden_by_folder.setdefault(k, set())
        keep_idx = self.index
        if base in s:
            s.remove(base)
            msg = f"已取消屏蔽 {base}"
        else:
            s.add(base)
            msg = f"已屏蔽 {base}（未刪除原檔，可於左側「已屏蔽」還原）"
        self._rebuild_list(keep=False, keep_index=keep_idx)
        self.status_message.emit(msg, False)

    def unhide_all(self):
        k = self._folder_key()
        if k and k in self._hidden_by_folder:
            cnt = len(self._hidden_by_folder[k])
            self._hidden_by_folder.pop(k, None)
            self._show_hidden = False
            self._rebuild_list(keep=True)
            self.status_message.emit(f"已取消屏蔽本資料夾共 {cnt} 張照片", False)

    # -- 清單重建（套用檔名 / 日期 / 已用 / 手動屏蔽） --------------------
    def _rebuild_list(self, keep=False, select=None, keep_index: int | None = None):
        if self.cwd is None:
            return
        prev = self.current_path() if keep else None
        flt = self.filter_edit.text().strip().lower()
        hidden_set = self._current_hidden_set()

        dirs = [d for d in self._all_dirs if not flt or flt in os.path.basename(d).lower()]
        imgs = []
        for p in self._all_images:
            base = os.path.basename(p)
            if flt and flt not in base.lower():
                continue
            if self._selected_dates is not None and self._image_dates.get(p) not in self._selected_dates:
                continue
            if self._hide_used and stem(p) in self.used:
                continue
            if not self._show_hidden and base in hidden_set:
                continue
            imgs.append(p)

        lw = self.list_widget
        lw.blockSignals(True)
        lw.clear()
        self.entries = []

        if self.cwd != "":
            self.entries.append(("up", None))
            item = QListWidgetItem(self._icon_up, ".. (上一層)")
            item.setForeground(QColor(COLOR_TEXT_MUTED))
            lw.addItem(item)

        for d in dirs:
            self.entries.append(("dir", d))
            name = os.path.basename(d.rstrip("\\/")) or d
            icon = self._icon_drive if self.cwd == "" else self._icon_dir
            item = QListWidgetItem(icon, name)
            item.setToolTip(d)
            lw.addItem(item)

        self.images = imgs
        self._img_offset = len(self.entries)
        for p in imgs:
            self.entries.append(("img", p))
            item = QListWidgetItem(os.path.basename(p))
            lw.addItem(item)

        self._apply_item_styles()
        lw.blockSignals(False)

        # 更新「已屏蔽 N ▾」按鈕顯示
        hidden_in_dir = sum(1 for p in self._all_images if os.path.basename(p) in hidden_set)
        if hidden_in_dir > 0:
            prefix = "顯示已屏蔽" if self._show_hidden else "已屏蔽"
            self.hidden_btn.setText(f"{prefix} {hidden_in_dir} ▾")
            self.hidden_btn.show()
        else:
            self._show_hidden = False
            self.hidden_btn.hide()

        # 決定選取列
        target = None
        if prev in imgs:
            target = self._img_offset + imgs.index(prev)
        elif keep_index is not None and imgs:
            target = self._img_offset + max(0, min(keep_index, len(imgs) - 1))
        elif select:
            key = os.path.normcase(os.path.abspath(select))
            target = next(
                (i for i, (_, p) in enumerate(self.entries)
                 if p and os.path.normcase(os.path.abspath(p)) == key),
                None,
            )
        if target is None:
            target = self._img_offset if imgs else (1 if len(self.entries) > 1 else 0)

        self.index = -1
        if self.entries and 0 <= target < len(self.entries):
            self._select_entry(target)
            if not imgs:
                self._emit_empty_reason()
        else:
            self._emit_empty_reason()

    def _emit_empty_reason(self):
        if not self._all_images:
            self.image_changed.emit(None, "此資料夾沒有照片\n雙擊或按 Enter 進入資料夾，按 Backspace 返回上一層")
        elif self._date_locked and self._selected_dates:
            dates_str = "、".join(sorted(self._selected_dates, reverse=True))
            self.image_changed.emit(
                None,
                f"目前鎖定的日期（{dates_str}）在此資料夾沒有照片\n"
                "切換至其他資料夾會自動套用鎖定，或取消左側「鎖定日期」",
            )
        else:
            self.image_changed.emit(None, "目前日期或屏蔽條件下沒有可顯示的照片\n請切換上方日期篩選或取消屏蔽")

    def _update_count(self):
        n_dirs = sum(1 for k, _ in self.entries if k == "dir")
        n_vis = len(self.images)
        n_all = len(self._all_images)
        n_used = sum(1 for p in self._all_images if stem(p) in self.used)
        parts = []
        if n_dirs:
            parts.append(f"資料夾 {n_dirs}")
        parts.append(f"照片 {n_vis}/{n_all}" if n_vis != n_all else f"照片 {n_all}")
        if n_used:
            parts.append(f"已用 {n_used}")
        self.count_label.setText(" · ".join(parts))

    # -- 右鍵清單選單 -----------------------------------------------------
    def _on_list_context_menu(self, pos):
        item = self.list_widget.itemAt(pos)
        if item is None:
            return
        row = self.list_widget.row(item)
        if not (0 <= row < len(self.entries)):
            return
        kind, path = self.entries[row]
        if kind != "img":
            return

        self._select_entry(row)
        base = os.path.basename(path)
        d_str = self._image_dates.get(path, "")
        is_hidden = base in self._current_hidden_set()

        menu = QMenu(self)
        act_hide = menu.addAction(f"{'取消屏蔽' if is_hidden else '屏蔽'}此照片 (H)")
        act_hide.triggered.connect(lambda: self.toggle_hide_path(path))

        if d_str:
            menu.addSeparator()
            act_only_lock = menu.addAction(f"鎖定此日期 ({d_str})（跨資料夾保留）")
            act_only_lock.triggered.connect(lambda: self.only_date(d_str, lock=True))
            if self._date_locked and self._selected_dates and d_str not in self._selected_dates:
                act_add_lock = menu.addAction(f"將 {d_str} 加入鎖定日期")
                act_add_lock.triggered.connect(lambda: self.add_locked_date(d_str))
            act_only = menu.addAction(f"僅本資料夾顯示 {d_str}")
            act_only.triggered.connect(lambda: self.only_date(d_str, lock=False))
            act_excl = menu.addAction(f"屏蔽 {d_str} 的所有照片")
            act_excl.triggered.connect(lambda: self.exclude_date(d_str))

        if self._selected_dates is not None or self._date_locked or self._current_hidden_set():
            menu.addSeparator()
            if self._selected_dates is not None or self._date_locked:
                act_all = menu.addAction("顯示全部日期並解除鎖定")
                act_all.triggered.connect(self.show_all_dates)
            if self._current_hidden_set():
                act_unhide = menu.addAction("取消本資料夾全部屏蔽")
                act_unhide.triggered.connect(self.unhide_all)

        menu.exec(self.list_widget.viewport().mapToGlobal(pos))

    # -- 選取與切換 -------------------------------------------------------
    def _select_entry(self, row: int):
        if not (0 <= row < len(self.entries)):
            return
        self.list_widget.blockSignals(True)
        self.list_widget.setCurrentRow(row)
        self.list_widget.blockSignals(False)
        self._on_row_changed(row)

    def _on_row_changed(self, row: int):
        if not (0 <= row < len(self.entries)):
            return
        kind, path = self.entries[row]
        if kind == "img":
            idx = row - self._img_offset
            if idx != self.index:
                self.index = idx
                self.image_changed.emit(path, "")
        elif not self.images:
            self.index = -1
            self._emit_empty_reason()

    def _on_item_activated(self, item: QListWidgetItem):
        row = self.list_widget.row(item)
        if not (0 <= row < len(self.entries)):
            return
        kind, path = self.entries[row]
        if kind == "up":
            self.go_up()
        elif kind == "dir":
            self.open_folder(path)

    def show_image(self, idx: int):
        if self.images:
            idx = max(0, min(idx, len(self.images) - 1))
            self._select_entry(self._img_offset + idx)

    def next_image(self, step: int = 1):
        if self.images:
            self.show_image(max(self.index, -1) + step)

    def prev_image(self):
        if self.images:
            self.show_image(max(self.index, 0) - 1)

    def first_image(self):
        self.show_image(0)

    def last_image(self):
        self.show_image(len(self.images) - 1)

    # -- 查詢 -------------------------------------------------------------
    def current_path(self):
        return self.images[self.index] if 0 <= self.index < len(self.images) else None

    def current_name(self):
        p = self.current_path()
        return stem(p) if p else None

    def current_date(self) -> str:
        p = self.current_path()
        return self._image_dates.get(p, "") if p else ""

    def neighbor_path(self, step: int = 1):
        i = self.index + step
        return self.images[i] if 0 <= self.index and 0 <= i < len(self.images) else None

    def find(self, name: str) -> int:
        """依名稱(不含副檔名)在目前顯示清單中找圖片索引，找不到回傳 -1。"""
        for i, p in enumerate(self.images):
            if stem(p) == name:
                return i
        return -1

    def exists_in_folder(self, name: str) -> bool:
        """依名稱(不含副檔名)判斷資料夾內是否存在此照片（含被篩選／隱藏者）。"""
        return any(stem(p) == name for p in self._all_images)

    # -- 已使用與屏蔽樣式 -------------------------------------------------
    def set_used(self, used_map: dict):
        self.used = dict(used_map or {})
        if self._hide_used:
            self._rebuild_list(keep=True)
        else:
            self._apply_item_styles()

    def _apply_item_styles(self):
        hidden_set = self._current_hidden_set()
        for i, (kind, path) in enumerate(self.entries):
            if kind != "img":
                continue
            item = self.list_widget.item(i)
            if item is None:
                continue
            base = os.path.basename(path)
            name = stem(path)
            d_str = self._image_dates.get(path, "")
            refs = self.used.get(name)
            is_hidden = base in hidden_set

            f = QFont()
            f.setStrikeOut(is_hidden)
            item.setFont(f)

            tip_lines = [base]
            if d_str:
                tip_lines.append(f"日期：{d_str}")
            if is_hidden:
                item.setIcon(self._icon_hidden)
                item.setForeground(QColor("#94A3B8"))
                tip_lines.append("已屏蔽（右鍵或按 H 取消屏蔽）")
            elif refs:
                item.setIcon(self._icon_used)
                item.setForeground(QColor(COLOR_USED_FILE))
                tip_lines.append(f"✓ 已用於：{'、'.join(refs)}")
            else:
                item.setIcon(self._icon_unused)
                item.setForeground(QColor(COLOR_TEXT))
            item.setToolTip("\n".join(tip_lines))
        self._update_count()
