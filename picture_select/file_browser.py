# -*- coding: utf-8 -*-
"""左側檔案瀏覽元件：上一層、返回紀錄、路徑列、篩選、已使用標記。"""
import os

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtGui import QColor, QIcon, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QStyle,
    QVBoxLayout,
)

from .config import COLOR_TEXT, COLOR_TEXT_MUTED, COLOR_USED_FILE, IMAGE_EXTS, IS_WIN
from .utils import list_drives, natural_key, stem


def _make_photo_icon(used: bool) -> QIcon:
    """繪製乾淨的小圖示，避免不同作業系統字型缺字或 emoji 跑版。"""
    pm = QPixmap(16, 16)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    if used:
        p.setBrush(QColor("#059669"))
        p.setPen(Qt.NoPen)
        p.drawEllipse(1, 1, 14, 14)
        pen = QPen(QColor("#FFFFFF"), 1.8, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
        p.setPen(pen)
        p.drawLine(4, 8, 7, 11)
        p.drawLine(7, 11, 12, 5)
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


class FileBrowser(QFrame):
    image_changed = Signal(object, str)  # (path or None, message)
    status_message = Signal(str, bool)   # (message, is_error)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("PanelCard")
        self.cwd = None          # 目前資料夾；"" 代表磁碟清單 (Windows)
        self.history = []        # 瀏覽歷史，支援返回上一個位置
        self.entries = []        # [(kind, path)] kind in ("up", "dir", "img")
        self.images = []         # 目前資料夾所有圖片 (完整路徑)
        self.index = -1          # 目前圖片索引
        self._img_offset = 0
        self.used = {}           # {stem: ["第2列遠", ...]}

        self._icon_unused = _make_photo_icon(False)
        self._icon_used = _make_photo_icon(True)
        self._icon_dir = self.style().standardIcon(QStyle.SP_DirIcon)
        self._icon_up = self.style().standardIcon(QStyle.SP_FileDialogToParent)
        self._icon_drive = self.style().standardIcon(QStyle.SP_DriveHDIcon)

        self._build()

    def _build(self):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(6)

        # 第一列：導覽按鈕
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

        # 路徑列
        self.path_edit = QLineEdit()
        self.path_edit.setPlaceholderText("貼上資料夾路徑後按 Enter…")
        self.path_edit.setToolTip("目前位置（按 Ctrl+L 聚焦，可貼上路徑後按 Enter 切換）")
        self.path_edit.returnPressed.connect(self._on_path_entered)
        lay.addWidget(self.path_edit)

        # 篩選列
        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("篩選檔名… (Ctrl+F)")
        self.filter_edit.setClearButtonEnabled(True)
        self.filter_edit.textChanged.connect(lambda _: self.refresh(keep=True))
        self.filter_edit.returnPressed.connect(self.focus_list)
        lay.addWidget(self.filter_edit)

        # 檔案清單
        self.list_widget = QListWidget()
        self.list_widget.setObjectName("FileList")
        self.list_widget.setIconSize(QSize(16, 16))
        self.list_widget.setUniformItemSizes(True)
        self.list_widget.setTextElideMode(Qt.ElideMiddle)
        self.list_widget.currentRowChanged.connect(self._on_row_changed)
        self.list_widget.itemActivated.connect(self._on_item_activated)
        lay.addWidget(self.list_widget, 1)

        # 精簡底部統計列
        self.count_label = QLabel("")
        self.count_label.setObjectName("MutedLabel")
        self.count_label.setContentsMargins(4, 2, 4, 0)
        lay.addWidget(self.count_label)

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
            self.status_message.emit(f"無法讀取資料夾：{exc}", True)
            return

        flt = self.filter_edit.text().strip().lower()
        if flt:
            dirs = [d for d in dirs if flt in os.path.basename(d).lower()]
            imgs = [p for p in imgs if flt in os.path.basename(p).lower()]
        dirs.sort(key=lambda p: natural_key(os.path.basename(p) or p))
        imgs.sort(key=lambda p: natural_key(os.path.basename(p)))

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
            item.setToolTip(os.path.basename(p))
            lw.addItem(item)

        self._apply_used_style()
        lw.blockSignals(False)

        target = None
        if prev in imgs:
            target = self._img_offset + imgs.index(prev)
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
        else:
            self.image_changed.emit(None, "此資料夾沒有照片")

    def _update_count(self):
        n_dirs = sum(1 for k, _ in self.entries if k == "dir")
        n_imgs = len(self.images)
        n_used = sum(1 for p in self.images if stem(p) in self.used)
        used_txt = f" · 已用 {n_used}" if n_used else ""
        self.count_label.setText(f"資料夾 {n_dirs} · 照片 {n_imgs}{used_txt}")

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
            self.image_changed.emit(None, "此資料夾沒有照片\n雙擊或按 Enter 進入資料夾，按 Backspace 返回上一層")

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

    def neighbor_path(self, step: int = 1):
        i = self.index + step
        return self.images[i] if 0 <= self.index and 0 <= i < len(self.images) else None

    def find(self, name: str) -> int:
        """依名稱(不含副檔名)找圖片索引，找不到回傳 -1。"""
        for i, p in enumerate(self.images):
            if stem(p) == name:
                return i
        return -1

    # -- 已使用標記 -------------------------------------------------------
    def set_used(self, used_map: dict):
        self.used = dict(used_map or {})
        self._apply_used_style()

    def _apply_used_style(self):
        for i, (kind, path) in enumerate(self.entries):
            if kind != "img":
                continue
            item = self.list_widget.item(i)
            if item is None:
                continue
            name = stem(path)
            refs = self.used.get(name)
            if refs:
                item.setIcon(self._icon_used)
                item.setForeground(QColor(COLOR_USED_FILE))
                item.setToolTip(f"{os.path.basename(path)}\n✓ 已用於：{'、'.join(refs)}")
            else:
                item.setIcon(self._icon_unused)
                item.setForeground(QColor(COLOR_TEXT))
                item.setToolTip(os.path.basename(path))
        self._update_count()
