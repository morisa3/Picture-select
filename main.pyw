# -*- coding: utf-8 -*-
"""程式進入點。.pyw 以 pythonw 執行時不會出現黑色主控台視窗。

因為沒有主控台，啟動失敗時會把錯誤寫到 error.log 並用對話框顯示。
"""
import os
import sys
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)


def _report(msg):
    try:
        with open(os.path.join(HERE, "error.log"), "a", encoding="utf-8") as f:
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
    from picture_select import main
    main()
except Exception:
    _report(traceback.format_exc())
