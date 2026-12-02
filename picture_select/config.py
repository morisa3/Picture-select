# -*- coding: utf-8 -*-
"""常數、顏色、快捷鍵說明，以及設定檔讀寫。"""
import json
import os
import sys

APP_TITLE = "照片選取填表工具"
IS_WIN = sys.platform.startswith("win")
CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".picture_select.json")

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
try:  # 選用：支援 iPhone HEIC
    import pillow_heif  # type: ignore

    pillow_heif.register_heif_opener()
    IMAGE_EXTS |= {".heic", ".heif"}
except ImportError:
    pass

MAX_IMAGE_SIDE = 4000  # 載入時先縮到此尺寸，加速顯示
IMAGE_CACHE_SIZE = 8

COLOR_DONE_BOTH = "#d4f0d4"  # 遠照+近照都有 (缺失)
COLOR_DONE_FAR = "#dbe7ff"   # 只有遠照 (良好/無法檢測)
COLOR_USED_FILE = "#1a7f37"  # 已填入 Excel 的照片
COLOR_ERROR = "#c5221f"
COLOR_WARN = "#e37400"
COLOR_ACCENT = "#0b57d0"

DEFAULTS = {
    "geometry": "1500x900",
    "folder": "",
    "excel": "",
    "sheet": "",
    "header_row": 1,
    "far_col": "I",
    "near_col": "J",
    "offset": 1,
    "show_cols": "",
    "auto_next_row": True,
    "auto_next_img": True,
    "backup": True,
    "autosave": False,
    "left_w": 280,
    "right_w": 340,
    "view_ratio": 0.6,
}

SHORTCUTS = [
    ("瀏覽", ""),
    ("← / →  或  A / D", "上一張 / 下一張照片"),
    ("Home / End", "第一張 / 最後一張照片"),
    ("Enter / 雙擊", "進入資料夾"),
    ("Backspace / Alt+↑", "回上一層資料夾"),
    ("Ctrl+F", "篩選檔名 (Esc 離開輸入框)"),
    ("+ / - / 滾輪", "放大 / 縮小 (拖曳可平移)"),
    ("0 / 雙擊圖片", "符合視窗 / 100%"),
    ("Excel 列", ""),
    ("W / S", "上一列 / 下一列"),
    ("U", "跳到下一個未填的列"),
    ("填入", ""),
    ("Space", "缺失：遠照=本張，近照=連號，並跳下一列"),
    ("G", "良好/無法檢測：只填遠照，並跳下一列"),
    ("F", "只填遠照 (目前照片)"),
    ("N", "只填近照 (目前照片)"),
    ("L", "連號：依遠照值 ± 連號差 填入近照"),
    ("Delete", "清除本列 遠照/近照"),
    ("Ctrl+Z", "復原"),
    ("檔案", ""),
    ("Ctrl+O", "開啟 Excel"),
    ("Ctrl+S", "儲存 Excel"),
    ("F5", "重新整理資料夾"),
    ("F1", "顯示快捷鍵說明"),
]


class Config(dict):
    """以 dict 形式存取設定，啟動時讀取、關閉時寫回 JSON。"""

    def __init__(self, path=CONFIG_PATH):
        super().__init__(DEFAULTS)
        self.path = path
        try:
            with open(path, encoding="utf-8") as f:
                self.update(json.load(f))
        except Exception:
            pass

    def save(self):
        try:
            with open(self.path, "w", encoding="utf-8") as f:
                json.dump(self, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
