# -*- coding: utf-8 -*-
"""照片選取填表工具 (PySide6)：一邊看照片、一邊把照片名稱填入 Excel 遠照/近照欄。

模組說明
  config.py       常數、配色、快捷鍵說明、設定檔
  styles.py       PySide6 全域樣式表 (QSS)
  utils.py        共用小工具 (連號、欄位解析、自然排序…)
  excel_model.py  Excel 讀寫 (不含介面)
  image_viewer.py 中央看圖元件 (QGraphicsView 縮放、平移、旋轉、快取)
  file_browser.py 左側檔案瀏覽元件 (上一層、返回、路徑列、篩選、已使用標記)
  excel_table.py  下方全寬 Excel 表格元件 (自動欄寬、篩選、進度條、右鍵鎖定欄位)
  ops_panel.py    右側精簡操作區 (動態預覽按鈕、缺失敘述、流程開關)
  toolbar.py      上方精簡工具列
  dialogs.py      設定對話框與快捷鍵說明視窗
  keybindings.py  快捷鍵過濾器 (改按鍵改這裡)
  app.py          主視窗：組合各元件與填入/復原/儲存流程
"""
__version__ = "3.0.0"


def main():
    import sys

    from PySide6.QtWidgets import QApplication

    from .app import MainWindow
    from .styles import build_stylesheet

    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setStyleSheet(build_stylesheet())

    win = MainWindow()
    win.show()
    sys.exit(app.exec())
