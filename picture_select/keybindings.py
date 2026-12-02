# -*- coding: utf-8 -*-
"""PySide6 全域與單鍵快捷鍵過濾器（輸入框自動讓位、不與清單/表格預設鍵衝突）。"""
from PySide6.QtCore import QEvent, QObject, Qt
from PySide6.QtWidgets import (
    QAbstractSpinBox,
    QApplication,
    QComboBox,
    QLineEdit,
    QPlainTextEdit,
    QTextEdit,
)


def is_text_input(widget) -> bool:
    """焦點位於文字輸入元件時，單鍵快捷鍵不攔截。"""
    if widget is None:
        return False
    if isinstance(widget, (QLineEdit, QAbstractSpinBox, QPlainTextEdit)):
        return not widget.isReadOnly() if hasattr(widget, "isReadOnly") else True
    if isinstance(widget, QTextEdit):
        return not widget.isReadOnly()
    if isinstance(widget, QComboBox):
        return widget.isEditable()
    return False


class ShortcutFilter(QObject):
    """安裝於 QApplication，僅在主視窗為作用中視窗時處理快捷鍵。"""

    def __init__(self, win):
        super().__init__(win)
        self.win = win

    def eventFilter(self, obj, event):
        if event.type() != QEvent.KeyPress:
            return False
        if QApplication.activeWindow() is not self.win:
            return False

        key = event.key()
        mods = event.modifiers()
        ctrl = bool(mods & Qt.ControlModifier)
        alt = bool(mods & Qt.AltModifier)
        shift = bool(mods & Qt.ShiftModifier)

        # -- 1. 全域組合鍵（任何焦點皆有效） -------------------------------
        if key == Qt.Key_Escape:
            self.win.browser.focus_list()
            return True
        if key == Qt.Key_F1:
            self.win.show_help()
            return True
        if key == Qt.Key_F5:
            self.win.browser.refresh(keep=True)
            return True

        if ctrl and not alt:
            ctrl_map = {
                Qt.Key_O: self.win.open_excel,
                Qt.Key_S: self.win.save_excel,
                Qt.Key_Z: self.win.undo,
                Qt.Key_F: self.win.browser.focus_filter,
                Qt.Key_L: self.win.browser.focus_path,
                Qt.Key_Comma: self.win.open_settings,
            }
            fn = ctrl_map.get(key)
            if fn:
                fn()
                return True

        if alt and not ctrl:
            if key == Qt.Key_Up:
                self.win.browser.go_up()
                return True
            if key == Qt.Key_Left:
                self.win.browser.go_back()
                return True

        # -- 2. 輸入框中不觸發單鍵快捷鍵 -----------------------------------
        focus_w = QApplication.focusWidget()
        if is_text_input(focus_w):
            return False

        if ctrl or alt:
            return False

        # -- 3. 單鍵快捷鍵 -------------------------------------------------
        b = self.win.browser
        v = self.win.viewer
        t = self.win.table

        single_map = {
            Qt.Key_Left: b.prev_image,
            Qt.Key_A: b.prev_image,
            Qt.Key_Right: b.next_image,
            Qt.Key_D: b.next_image,
            Qt.Key_Home: b.first_image,
            Qt.Key_End: b.last_image,
            Qt.Key_Backspace: b.go_up,
            Qt.Key_Space: self.win.act_defect,
            Qt.Key_G: self.win.act_good,
            Qt.Key_F: self.win.act_far,
            Qt.Key_N: self.win.act_near,
            Qt.Key_L: self.win.act_seq,
            Qt.Key_Delete: self.win.act_clear,
            Qt.Key_W: t.prev_row,
            Qt.Key_S: t.next_row,
            Qt.Key_U: self.win.next_empty_row,
            Qt.Key_R: v.rotate_cw,
            Qt.Key_Plus: lambda: v.zoom_by(1.25),
            Qt.Key_Equal: lambda: v.zoom_by(1.25),
            Qt.Key_Minus: lambda: v.zoom_by(1 / 1.25),
            Qt.Key_0: v.fit,
        }

        if not shift or key in (Qt.Key_Plus,):
            fn = single_map.get(key)
            if fn:
                fn()
                return True

        return False
