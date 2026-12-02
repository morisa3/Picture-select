# -*- coding: utf-8 -*-
"""照片選取填表工具：一邊看照片、一邊把照片名稱填入 Excel 遠照/近照欄。

模組說明
  config.py       常數、顏色、快捷鍵說明、設定檔
  utils.py        共用小工具 (連號、欄位解析…)
  excel_model.py  Excel 讀寫 (不含介面)
  image_viewer.py 看圖元件
  file_browser.py 檔案瀏覽元件
  excel_table.py  Excel 表格元件
  ops_panel.py    右側操作區
  toolbar.py      上方工具列
  keybindings.py  快捷鍵 (改按鍵改這裡)
  help_dialog.py  快捷鍵說明視窗
  app.py          主視窗：組合元件 + 填入/復原/儲存流程
"""
__version__ = "2.0.0"


def main():
    import tkinter as tk

    from .app import App
    from .config import IS_WIN

    if IS_WIN:
        try:  # 高 DPI 螢幕不模糊 (需在建立視窗前呼叫)
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    root = tk.Tk()
    App(root)
    root.mainloop()
