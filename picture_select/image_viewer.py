# -*- coding: utf-8 -*-
"""看圖元件：符合視窗 / 縮放 / 拖曳平移 / 預先載入快取。"""
import math
import os
from collections import OrderedDict

import tkinter as tk
from tkinter import ttk

from PIL import Image, ImageOps, ImageTk

from .config import IMAGE_CACHE_SIZE, MAX_IMAGE_SIDE


class ImageViewer(ttk.Frame):
    def __init__(self, master, on_zoom_change=None):
        super().__init__(master)
        self.canvas = tk.Canvas(self, bg="#202124", highlightthickness=0, cursor="fleur")
        self.canvas.pack(fill="both", expand=True)
        self.on_zoom_change = on_zoom_change
        self.cache = OrderedDict()
        self.img = None
        self.path = None
        self.scale = None   # None = 符合視窗
        self.center = None  # 影像座標中的檢視中心
        self._tk = None
        self._drag = None
        self._after = None
        c = self.canvas
        c.bind("<Configure>", lambda e: self._schedule())
        c.bind("<ButtonPress-1>", self._drag_start)
        c.bind("<B1-Motion>", self._drag_move)
        c.bind("<Double-Button-1>", lambda e: self.toggle_actual(e.x, e.y))
        c.bind("<MouseWheel>", lambda e: self.zoom_by(1.2 if e.delta > 0 else 1 / 1.2, e.x, e.y))
        c.bind("<Button-4>", lambda e: self.zoom_by(1.2, e.x, e.y))
        c.bind("<Button-5>", lambda e: self.zoom_by(1 / 1.2, e.x, e.y))

    # -- 載入 --------------------------------------------------------------
    def _open(self, path):
        if path in self.cache:
            self.cache.move_to_end(path)
            return self.cache[path]
        im = Image.open(path)
        try:
            im.draft("RGB", (MAX_IMAGE_SIDE, MAX_IMAGE_SIDE))  # JPEG 快速縮小解碼
        except Exception:
            pass
        im = ImageOps.exif_transpose(im)
        if im.mode not in ("RGB", "RGBA"):
            im = im.convert("RGBA" if "A" in im.getbands() else "RGB")
        im.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE))
        self.cache[path] = im
        while len(self.cache) > IMAGE_CACHE_SIZE:
            self.cache.popitem(last=False)
        return im

    def preload(self, path):
        try:
            self._open(path)
        except Exception:
            pass

    def load(self, path):
        self.path, self.scale, self.center = path, None, None
        try:
            self.img = self._open(path)
        except Exception as exc:
            self.img = None
            self._message(f"無法開啟圖片\n{os.path.basename(path)}\n{exc}")
            return
        self.render()

    def clear(self, text="請在左側選擇照片"):
        self.img = self.path = None
        self._message(text)

    def _message(self, text):
        self.canvas.delete("all")
        w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
        self.canvas.create_text(w // 2, h // 2, text=text, fill="#9aa0a6", font=("", 14), justify="center")

    # -- 繪製 --------------------------------------------------------------
    def _schedule(self):
        if self._after:
            self.after_cancel(self._after)
        self._after = self.after(30, self.render)

    def current_scale(self):
        if self.img is None:
            return 1.0
        if self.scale is not None:
            return self.scale
        w, h = max(self.canvas.winfo_width(), 1), max(self.canvas.winfo_height(), 1)
        return min(w / self.img.width, h / self.img.height)

    def render(self):
        self._after = None
        if self.img is None:
            if self.path is None:
                self._message("請在左側選擇照片")
            return
        w, h = max(self.canvas.winfo_width(), 1), max(self.canvas.winfo_height(), 1)
        iw, ih = self.img.size
        s = self.current_scale()
        if self.scale is None or self.center is None:
            self.center = [iw / 2, ih / 2]
        x0, y0 = self.center[0] - w / (2 * s), self.center[1] - h / (2 * s)
        bx0, by0 = max(0, int(x0)), max(0, int(y0))
        bx1, by1 = min(iw, math.ceil(x0 + w / s)), min(ih, math.ceil(y0 + h / s))
        self.canvas.delete("all")
        if bx1 > bx0 and by1 > by0:  # 只裁切可見範圍再縮放，放大時也很快
            region = self.img.crop((bx0, by0, bx1, by1))
            size = (max(1, round((bx1 - bx0) * s)), max(1, round((by1 - by0) * s)))
            region = region.resize(size, Image.NEAREST if s >= 3 else Image.BILINEAR)
            self._tk = ImageTk.PhotoImage(region)
            self.canvas.create_image(round((bx0 - x0) * s), round((by0 - y0) * s), image=self._tk, anchor="nw")
        if self.on_zoom_change:
            self.on_zoom_change(s, self.scale is None)

    # -- 縮放 / 平移 --------------------------------------------------------
    def zoom_by(self, factor, ex=None, ey=None):
        if self.img is None:
            return
        w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
        if ex is None:
            ex, ey = w / 2, h / 2
        s = self.current_scale()
        if self.center is None:
            self.center = [self.img.width / 2, self.img.height / 2]
        ns = min(max(s * factor, 0.02), 20)
        ix = self.center[0] + (ex - w / 2) / s   # 游標下的影像點維持不動
        iy = self.center[1] + (ey - h / 2) / s
        self.center = [ix - (ex - w / 2) / ns, iy - (ey - h / 2) / ns]
        self.scale = ns
        self.render()

    def fit(self):
        self.scale = None
        self.render()

    def toggle_actual(self, ex=None, ey=None):
        if self.img is None:
            return
        if self.scale is None or abs(self.scale - 1) > 1e-6:
            self.zoom_by(1.0 / self.current_scale(), ex, ey)
        else:
            self.fit()

    def _drag_start(self, e):
        self.canvas.focus_set()
        self._drag = (e.x, e.y)

    def _drag_move(self, e):
        if self.img is None or self._drag is None:
            return
        s = self.current_scale()
        if self.scale is None:
            self.scale = s
        self.center[0] -= (e.x - self._drag[0]) / s
        self.center[1] -= (e.y - self._drag[1]) / s
        self._drag = (e.x, e.y)
        self.render()
