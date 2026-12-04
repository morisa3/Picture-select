# -*- coding: utf-8 -*-
"""常數、配色、快捷鍵說明與設定檔讀寫。"""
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
IMAGE_CACHE_SIZE = 10

# 語意配色 (現代淺色介面 + 深色看圖畫布)
COLOR_BG = "#F3F5F8"
COLOR_SURFACE = "#FFFFFF"
COLOR_SURFACE_ALT = "#F8FAFC"
COLOR_BORDER = "#DCE2EA"
COLOR_TEXT = "#1E293B"
COLOR_TEXT_MUTED = "#64748B"

COLOR_ACCENT = "#2563EB"
COLOR_ACCENT_HOVER = "#1D4ED8"
COLOR_ACCENT_SOFT = "#EFF6FF"

COLOR_SUCCESS = "#059669"
COLOR_SUCCESS_HOVER = "#047857"
COLOR_SUCCESS_SOFT = "#ECFDF5"

COLOR_DONE_BOTH = "#E7F6EC"   # 遠照+近照都有 (缺失)
COLOR_DONE_FAR = "#EAF2FF"    # 只有遠照 (良好/無法檢測)
COLOR_ROW_SELECT = "#D6E6FF"  # 選取列背景 (高對比易讀)
COLOR_USED_FILE = "#047857"   # 已填入 Excel 的照片
COLOR_ERROR = "#DC2626"
COLOR_WARN = "#D97706"
COLOR_CANVAS = "#181A1F"

DEFAULTS = {
    "win_w": 1440,
    "win_h": 880,
    "win_maximized": False,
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
    "left_w": 250,
    "right_w": 295,
    "top_ratio": 0.62,
    "hidden_photos": {},
    "date_locked": False,
    "locked_dates": [],
}

SHORTCUTS = [
    ("照片瀏覽", ""),
    ("← / →  或  A / D", "上一張 / 下一張照片"),
    ("Home / End", "第一張 / 最後一張照片"),
    ("H", "屏蔽／取消屏蔽目前照片（不刪檔，可還原）"),
    ("Enter / 雙擊資料夾", "進入子資料夾"),
    ("Backspace / Alt+↑", "返回上一層資料夾"),
    ("Alt+←", "回到上一個瀏覽位置"),
    ("Ctrl+F", "篩選檔名（Esc 回到清單）"),
    ("Ctrl+L", "聚焦路徑列（可貼上路徑按 Enter）"),
    ("+ / - / 滾輪", "放大 / 縮小（左鍵拖曳平移）"),
    ("0 / 雙擊圖片", "符合視窗 / 切換 100%"),
    ("R", "向右旋轉預覽 90°"),
    ("Excel 列導覽", ""),
    ("W / S", "上一列 / 下一列"),
    ("U", "跳到下一個未填的列"),
    ("填入與編輯", ""),
    ("Space", "缺失：遠照 = 本張，近照 = 連號"),
    ("G", "良好 / 無法檢測：只填遠照（清除近照）"),
    ("F", "只填遠照（目前照片）"),
    ("N", "只填近照（目前照片）"),
    ("L", "填入連號：依遠照值 ± 連號差 填入近照"),
    ("雙擊儲存格 / F2", "直接原地編輯 Excel 儲存格內容"),
    ("E", "開啟整列編輯表單（修改缺失敘述、評等、備註等）"),
    ("Insert", "在目前列下方插入新缺失列"),
    ("Ctrl+D", "複製目前列到下方新列（清空遠/近照欄）"),
    ("Delete", "清除本列遠照與近照"),
    ("Ctrl+Z", "復原上一步（含填入、編輯、插入/刪除列）"),
    ("檔案與系統", ""),
    ("Ctrl+O", "開啟 Excel"),
    ("Ctrl+S", "儲存 Excel"),
    ("Ctrl+R", "從硬碟重新載入目前 Excel"),
    ("Ctrl+,", "開啟欄位與偏好設定"),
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
                data = json.load(f)
            if isinstance(data, dict):
                self.update(data)
        except Exception:
            pass

    def save(self):
        try:
            with open(self.path, "w", encoding="utf-8") as f:
                json.dump(self, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
