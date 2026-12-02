# -*- coding: utf-8 -*-
"""程式進入點。.pyw 以 pythonw 執行時不會出現黑色主控台視窗。

啟動前會自動檢查必要套件（PySide6 / Pillow / openpyxl），缺少時會跳出安裝進度視窗自動安裝。
若啟動失敗，會把詳細錯誤寫到 error.log 並以對話框顯示。
"""
import os
import sys
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
ERROR_LOG = os.path.join(HERE, "error.log")
REQ_FILE = os.path.join(HERE, "requirements.txt")


def _report(msg):
    try:
        with open(ERROR_LOG, "a", encoding="utf-8") as f:
            f.write(msg + "\n")
    except Exception:
        pass
    text = msg[-1500:] + "\n\n(詳細內容已寫入 error.log)"
    try:
        from PySide6.QtWidgets import QApplication, QMessageBox

        app = QApplication.instance() or QApplication(sys.argv)
        QMessageBox.critical(None, "照片選取填表工具 - 啟動失敗", text)
        return
    except Exception:
        pass
    try:
        import ctypes

        ctypes.windll.user32.MessageBoxW(0, text, "照片選取填表工具 - 啟動失敗", 0x10)
    except Exception:
        sys.stderr.write(text + "\n")


try:
    from picture_select.bootstrap import ensure_dependencies

    if not ensure_dependencies(REQ_FILE, ERROR_LOG):
        sys.exit(1)

    from picture_select import main
    main()
except SystemExit:
    raise
except Exception:
    _report(traceback.format_exc())
