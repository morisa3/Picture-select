# -*- coding: utf-8 -*-
"""中央看圖元件：QGraphicsView 硬體加速縮放、拖曳平移、符合視窗、100%、預覽旋轉與快取。"""
from __future__ import annotations

import os
from collections import OrderedDict

from PIL import Image, ImageOps
from PySide6.QtCore import QRectF, Qt, Signal
from PySide6.QtGui import QColor, QImage, QPainter, QPixmap, QTransform
from PySide6.QtWidgets import (
    QFrame,
    QGraphicsPixmapItem,
    QGraphicsScene,
    QGraphicsView,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from .config import COLOR_CANVAS, IMAGE_CACHE_SIZE, MAX_IMAGE_SIDE


def _pil_to_qpixmap(im: Image.Image) -> QPixmap:
    """安全地將 Pillow Image 轉為 QPixmap（獨立擁有記憶體緩衝，避免懸空指標）。"""
    if im.mode != "RGBA":
        im = im.convert("RGBA")
    data = im.tobytes("raw", "RGBA")
    qimg = QImage(data, im.width, im.height, im.width * 4, QImage.Format_RGBA8888).copy()
    return QPixmap.fromImage(qimg)


class _PhotoGraphicsView(QGraphicsView):
    zoom_changed = Signal(float, bool)  # (scale, is_fit)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("ImageCanvas")
        self._scene = QGraphicsScene(self)
        self.setScene(self._scene)
        self._pixmap_item = QGraphicsPixmapItem()
        self._pixmap_item.setTransformationMode(Qt.SmoothTransformation)
        self._scene.addItem(self._pixmap_item)

        self.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
        self.setDragMode(QGraphicsView.ScrollHandDrag)
        self.setTransformationAnchor(QGraphicsView.AnchorUnderMouse)
        self.setResizeAnchor(QGraphicsView.AnchorViewCenter)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.setFrameShape(QFrame.NoFrame)
        self.setBackgroundBrush(QColor(COLOR_CANVAS))

        self._has_image = False
        self._fit_mode = True
        self._empty_text = "請在左側選擇照片"

    def set_pixmap(self, pm: QPixmap | None, empty_text: str = ""):
        if pm is None or pm.isNull():
            self._has_image = False
            self._pixmap_item.setPixmap(QPixmap())
            self._scene.setSceneRect(QRectF())
            self._empty_text = empty_text or "請在左側選擇照片"
            self.viewport().update()
            self.zoom_changed.emit(0.0, True)
            return

        self._has_image = True
        self._empty_text = ""
        self._pixmap_item.setPixmap(pm)
        self._scene.setSceneRect(QRectF(pm.rect()))
        self.fit_to_view()

    def current_scale(self) -> float:
        return self.transform().m11()

    def fit_to_view(self):
        if not self._has_image:
            return
        self._fit_mode = True
        self.resetTransform()
        rect = self._scene.sceneRect()
        if not rect.isEmpty():
            self.fitInView(rect, Qt.KeepAspectRatio)
        self.zoom_changed.emit(self.current_scale(), True)

    def zoom_by(self, factor: float):
        if not self._has_image:
            return
        cur = self.current_scale()
        nxt = max(0.05, min(cur * factor, 20.0))
        real_factor = nxt / cur if cur else 1.0
        self._fit_mode = False
        self.scale(real_factor, real_factor)
        self.zoom_changed.emit(self.current_scale(), False)

    def toggle_actual(self, anchor_scene_pos=None):
        if not self._has_image:
            return
        if self._fit_mode or abs(self.current_scale() - 1.0) > 0.02:
            self._fit_mode = False
            self.resetTransform()
            if anchor_scene_pos is not None:
                self.centerOn(anchor_scene_pos)
            self.zoom_changed.emit(1.0, False)
        else:
            self.fit_to_view()

    def wheelEvent(self, event):
        if not self._has_image:
            return
        delta = event.angleDelta().y()
        if delta != 0:
            self.zoom_by(1.18 if delta > 0 else 1 / 1.18)
            event.accept()

    def mouseDoubleClickEvent(self, event):
        if self._has_image and event.button() == Qt.LeftButton:
            pos = self.mapToScene(event.position().toPoint())
            self.toggle_actual(pos)
            event.accept()
            return
        super().mouseDoubleClickEvent(event)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self._has_image and self._fit_mode:
            self.fit_to_view()

    def paintEvent(self, event):
        super().paintEvent(event)
        if not self._has_image and self._empty_text:
            painter = QPainter(self.viewport())
            painter.setPen(QColor("#94A3B8"))
            font = painter.font()
            font.setPointSize(11)
            painter.setFont(font)
            painter.drawText(self.viewport().rect(), Qt.AlignCenter, self._empty_text)
            painter.end()


class ImageViewer(QFrame):
    prev_requested = Signal()
    next_requested = Signal()
    hide_requested = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("PanelCard")
        self.cache: OrderedDict[str, QPixmap] = OrderedDict()
        self._base_pixmap: QPixmap | None = None
        self._rotation = 0
        self.path = None
        self._build()

    def _build(self):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        # 上方資訊與看圖控制列
        header = QWidget()
        header.setObjectName("ViewerHeader")
        header.setFixedHeight(40)
        hlay = QHBoxLayout(header)
        hlay.setContentsMargins(12, 4, 8, 4)
        hlay.setSpacing(6)

        self.name_label = QLabel("未選擇照片")
        self.name_label.setStyleSheet("font-size: 14px; font-weight: 700; color: #0F172A;")
        hlay.addWidget(self.name_label)

        self.date_label = QLabel("")
        self.date_label.setStyleSheet(
            "background-color: #F1F5F9; color: #475569; border-radius: 9px; "
            "padding: 1px 7px; font-size: 11px; font-weight: 600;"
        )
        self.date_label.hide()
        hlay.addWidget(self.date_label)

        self.index_label = QLabel("")
        self.index_label.setObjectName("MutedLabel")
        hlay.addWidget(self.index_label)

        self.used_badge = QLabel("")
        self.used_badge.setObjectName("UsedBadge")
        self.used_badge.hide()
        hlay.addWidget(self.used_badge)

        hlay.addStretch(1)

        # 縮放、屏蔽與翻頁控制
        def add_tool_btn(text, tip, slot, width=None):
            b = QPushButton(text)
            b.setProperty("variant", "icon")
            b.setToolTip(tip)
            b.setFocusPolicy(Qt.NoFocus)
            if width:
                b.setFixedWidth(width)
            b.clicked.connect(slot)
            hlay.addWidget(b)
            return b

        self.hide_btn = add_tool_btn("屏蔽", "屏蔽此照片不再顯示 (H)，不會刪除原檔", self.hide_requested.emit)
        self.hide_btn.setEnabled(False)

        sep0 = QFrame()
        sep0.setFrameShape(QFrame.VLine)
        sep0.setStyleSheet("color: #DCE2EA;")
        sep0.setFixedHeight(18)
        hlay.addWidget(sep0)

        add_tool_btn("−", "縮小 (-)", lambda: self.zoom_by(1 / 1.25), 28)
        self.zoom_btn = add_tool_btn("100%", "切換 100% 原寸 / 符合視窗 (雙擊圖片)", self.toggle_actual)
        self.zoom_btn.setMinimumWidth(52)
        add_tool_btn("＋", "放大 (+)", lambda: self.zoom_by(1.25), 28)
        add_tool_btn("符合", "符合視窗大小 (0)", self.fit)
        add_tool_btn("↻", "向右旋轉預覽 90° (R)", self.rotate_cw, 30)

        sep = QFrame()
        sep.setFrameShape(QFrame.VLine)
        sep.setStyleSheet("color: #DCE2EA;")
        sep.setFixedHeight(18)
        hlay.addWidget(sep)

        add_tool_btn("◀ 上一張", "上一張照片 (← / A)", self.prev_requested.emit)
        add_tool_btn("下一張 ▶", "下一張照片 (→ / D)", self.next_requested.emit)

        lay.addWidget(header)

        self.view = _PhotoGraphicsView()
        self.view.zoom_changed.connect(self._on_zoom_changed)
        lay.addWidget(self.view, 1)

    def _on_zoom_changed(self, scale: float, is_fit: bool):
        if scale <= 0:
            self.zoom_btn.setText("—")
        else:
            self.zoom_btn.setText(f"{scale * 100:.0f}%")

    # -- 資訊列更新 -------------------------------------------------------
    def set_meta(
        self,
        filename: str | None,
        index: int,
        total: int,
        used_refs: list[str] | None = None,
        date_str: str = "",
    ):
        if not filename:
            self.name_label.setText("未選擇照片")
            self.date_label.hide()
            self.index_label.setText("")
            self.used_badge.hide()
            self.hide_btn.setEnabled(False)
            return
        self.name_label.setText(filename)
        if date_str:
            self.date_label.setText(date_str)
            self.date_label.show()
        else:
            self.date_label.hide()
        self.index_label.setText(f"{index + 1} / {total}")
        self.hide_btn.setEnabled(True)
        if used_refs:
            self.used_badge.setText("✓ 已用於 " + "、".join(used_refs))
            self.used_badge.show()
        else:
            self.used_badge.hide()

    # -- 載入與快取 -------------------------------------------------------
    def _open_pixmap(self, path: str) -> QPixmap:
        if path in self.cache:
            self.cache.move_to_end(path)
            return self.cache[path]
        with Image.open(path) as im:
            try:
                im.draft("RGB", (MAX_IMAGE_SIDE, MAX_IMAGE_SIDE))
            except Exception:
                pass
            im = ImageOps.exif_transpose(im)
            im.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE))
            pm = _pil_to_qpixmap(im)
        self.cache[path] = pm
        while len(self.cache) > IMAGE_CACHE_SIZE:
            self.cache.popitem(last=False)
        return pm

    def preload(self, path: str):
        if not path or path in self.cache:
            return
        try:
            self._open_pixmap(path)
        except Exception:
            pass

    def load(self, path: str):
        self.path = path
        self._rotation = 0
        try:
            self._base_pixmap = self._open_pixmap(path)
        except Exception as exc:
            self._base_pixmap = None
            self.view.set_pixmap(None, f"無法開啟圖片\n{os.path.basename(path)}\n{exc}")
            return
        self.view.set_pixmap(self._base_pixmap)

    def clear(self, message: str = "請在左側選擇照片"):
        self.path = None
        self._base_pixmap = None
        self._rotation = 0
        self.view.set_pixmap(None, message)

    # -- 縮放與旋轉 -------------------------------------------------------
    def zoom_by(self, factor: float):
        self.view.zoom_by(factor)

    def fit(self):
        self.view.fit_to_view()

    def toggle_actual(self):
        self.view.toggle_actual()

    def rotate_cw(self):
        if self._base_pixmap is None:
            return
        self._rotation = (self._rotation + 90) % 360
        if self._rotation == 0:
            pm = self._base_pixmap
        else:
            pm = self._base_pixmap.transformed(QTransform().rotate(self._rotation), Qt.SmoothTransformation)
        self.view.set_pixmap(pm)
