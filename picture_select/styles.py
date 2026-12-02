# -*- coding: utf-8 -*-
"""PySide6 全域樣式表 (QSS)。"""
from .config import (
    COLOR_ACCENT,
    COLOR_ACCENT_HOVER,
    COLOR_ACCENT_SOFT,
    COLOR_BG,
    COLOR_BORDER,
    COLOR_CANVAS,
    COLOR_ERROR,
    COLOR_ROW_SELECT,
    COLOR_SUCCESS,
    COLOR_SUCCESS_HOVER,
    COLOR_SUCCESS_SOFT,
    COLOR_SURFACE,
    COLOR_SURFACE_ALT,
    COLOR_TEXT,
    COLOR_TEXT_MUTED,
    COLOR_WARN,
    IS_WIN,
)


def build_stylesheet() -> str:
    font_family = (
        '"Microsoft JhengHei UI", "Segoe UI", sans-serif'
        if IS_WIN
        else '"Noto Sans CJK TC", "Noto Sans", "WenQuanYi Zen Hei", sans-serif'
    )
    return f"""
    * {{
        font-family: {font_family};
        font-size: 13px;
        color: {COLOR_TEXT};
    }}

    QMainWindow, QDialog {{
        background-color: {COLOR_BG};
    }}

    QWidget#TopBar {{
        background-color: {COLOR_SURFACE};
        border-bottom: 1px solid {COLOR_BORDER};
    }}

    QFrame#PanelCard {{
        background-color: {COLOR_SURFACE};
        border: 1px solid {COLOR_BORDER};
        border-radius: 8px;
    }}

    QWidget#ViewerHeader, QWidget#TableHeader {{
        background-color: {COLOR_SURFACE};
        border-bottom: 1px solid {COLOR_BORDER};
        border-top-left-radius: 8px;
        border-top-right-radius: 8px;
    }}

    /* Splitter handles */
    QSplitter::handle {{
        background-color: transparent;
    }}
    QSplitter::handle:horizontal {{
        width: 6px;
    }}
    QSplitter::handle:vertical {{
        height: 6px;
    }}
    QSplitter::handle:hover {{
        background-color: #CBD5E1;
        border-radius: 3px;
    }}

    /* Standard buttons */
    QPushButton {{
        background-color: {COLOR_SURFACE};
        border: 1px solid {COLOR_BORDER};
        border-radius: 6px;
        padding: 5px 11px;
        min-height: 20px;
        font-weight: 500;
    }}
    QPushButton:hover {{
        background-color: {COLOR_SURFACE_ALT};
        border-color: #B8C4D4;
    }}
    QPushButton:pressed {{
        background-color: #E8EEF6;
    }}
    QPushButton:disabled {{
        color: #94A3B8;
        background-color: {COLOR_SURFACE_ALT};
        border-color: #E5EAF0;
    }}

    QPushButton[variant="primary"] {{
        background-color: {COLOR_ACCENT};
        color: #FFFFFF;
        border: 1px solid {COLOR_ACCENT};
        font-weight: 600;
    }}
    QPushButton[variant="primary"]:hover {{
        background-color: {COLOR_ACCENT_HOVER};
        border-color: {COLOR_ACCENT_HOVER};
    }}

    QPushButton[variant="saveDirty"] {{
        background-color: {COLOR_WARN};
        color: #FFFFFF;
        border: 1px solid {COLOR_WARN};
        font-weight: 600;
    }}
    QPushButton[variant="saveDirty"]:hover {{
        background-color: #B45309;
        border-color: #B45309;
    }}

    QPushButton[variant="subtle"] {{
        background-color: {COLOR_SURFACE_ALT};
        border: 1px solid {COLOR_BORDER};
        padding: 4px 9px;
    }}
    QPushButton[variant="subtle"]:hover {{
        background-color: #EAF0F7;
        border-color: #B8C4D4;
    }}

    QPushButton[variant="icon"] {{
        background-color: transparent;
        border: 1px solid transparent;
        border-radius: 5px;
        padding: 4px 7px;
        min-height: 20px;
    }}
    QPushButton[variant="icon"]:hover {{
        background-color: #EEF2F7;
        border-color: {COLOR_BORDER};
    }}
    QPushButton[variant="icon"]:pressed {{
        background-color: #E2E8F0;
    }}

    QPushButton[variant="lockPill"] {{
        background-color: {COLOR_ACCENT_SOFT};
        color: {COLOR_ACCENT};
        border: 1px solid #BFDBFE;
        border-radius: 14px;
        padding: 4px 12px;
        font-weight: 600;
    }}
    QPushButton[variant="lockPill"]:hover {{
        background-color: #DBEAFE;
        border-color: #93C5FD;
    }}

    QPushButton[variant="danger"] {{
        color: {COLOR_ERROR};
        background-color: {COLOR_SURFACE};
        border: 1px solid #FECACA;
    }}
    QPushButton[variant="danger"]:hover {{
        background-color: #FEF2F2;
        border-color: #FCA5A5;
    }}

    /* Segmented filter pills */
    QPushButton[variant="seg"] {{
        background-color: transparent;
        border: 1px solid transparent;
        border-radius: 5px;
        padding: 3px 10px;
        min-height: 18px;
        color: {COLOR_TEXT_MUTED};
        font-size: 12px;
        font-weight: 500;
    }}
    QPushButton[variant="seg"]:hover {{
        background-color: #EEF2F7;
        color: {COLOR_TEXT};
    }}
    QPushButton[variant="seg"]:checked {{
        background-color: {COLOR_ACCENT_SOFT};
        border-color: #BFDBFE;
        color: {COLOR_ACCENT};
        font-weight: 600;
    }}

    /* Big two-line action cards */
    QPushButton#DefectCardBtn {{
        background-color: {COLOR_ACCENT};
        border: 1px solid {COLOR_ACCENT};
        border-radius: 8px;
        padding: 0px;
        min-height: 50px;
        text-align: left;
    }}
    QPushButton#DefectCardBtn:hover {{
        background-color: {COLOR_ACCENT_HOVER};
        border-color: {COLOR_ACCENT_HOVER};
    }}
    QPushButton#DefectCardBtn:pressed {{
        background-color: #1E40AF;
    }}

    QPushButton#GoodCardBtn {{
        background-color: {COLOR_SUCCESS};
        border: 1px solid {COLOR_SUCCESS};
        border-radius: 8px;
        padding: 0px;
        min-height: 50px;
        text-align: left;
    }}
    QPushButton#GoodCardBtn:hover {{
        background-color: {COLOR_SUCCESS_HOVER};
        border-color: {COLOR_SUCCESS_HOVER};
    }}
    QPushButton#GoodCardBtn:pressed {{
        background-color: #065F46;
    }}

    /* Inputs */
    QLineEdit, QComboBox, QSpinBox {{
        background-color: {COLOR_SURFACE};
        border: 1px solid {COLOR_BORDER};
        border-radius: 6px;
        padding: 4px 8px;
        min-height: 20px;
    }}
    QLineEdit:focus, QComboBox:focus, QSpinBox:focus {{
        border-color: {COLOR_ACCENT};
    }}
    QComboBox::drop-down {{
        border: none;
        width: 22px;
    }}

    /* File list */
    QListWidget#FileList {{
        background-color: {COLOR_SURFACE};
        border: none;
        outline: none;
        padding: 2px 4px;
    }}
    QListWidget#FileList::item {{
        padding: 4px 6px;
        border-radius: 5px;
        margin: 1px 0px;
    }}
    QListWidget#FileList::item:hover {{
        background-color: #F1F5F9;
    }}
    QListWidget#FileList::item:selected {{
        background-color: {COLOR_ACCENT};
        color: #FFFFFF;
    }}

    /* Excel Table */
    QTableView#ExcelView {{
        background-color: {COLOR_SURFACE};
        border: none;
        gridline-color: #E8EDF3;
        selection-background-color: {COLOR_ROW_SELECT};
        selection-color: {COLOR_TEXT};
        outline: none;
    }}
    QTableView#ExcelView::item {{
        padding: 2px 8px;
    }}
    QTableView#ExcelView::item:selected {{
        background-color: {COLOR_ROW_SELECT};
        color: #0F172A;
    }}
    QHeaderView::section {{
        background-color: {COLOR_SURFACE_ALT};
        color: #334155;
        font-weight: 600;
        padding: 6px 8px;
        border: none;
        border-right: 1px solid {COLOR_BORDER};
        border-bottom: 1px solid {COLOR_BORDER};
    }}

    /* Locked slot mini cards */
    QFrame#SlotCard {{
        background-color: {COLOR_SURFACE_ALT};
        border: 1px solid {COLOR_BORDER};
        border-radius: 6px;
    }}

    /* Detail browser */
    QTextBrowser#DetailView {{
        background-color: {COLOR_SURFACE_ALT};
        border: 1px solid #E8EDF3;
        border-radius: 6px;
        padding: 6px 8px;
    }}

    /* Image viewer canvas */
    QGraphicsView#ImageCanvas {{
        background-color: {COLOR_CANVAS};
        border: none;
        border-bottom-left-radius: 8px;
        border-bottom-right-radius: 8px;
    }}

    /* Badges & labels */
    QLabel#MutedLabel {{
        color: {COLOR_TEXT_MUTED};
        font-size: 12px;
    }}
    QLabel#UsedBadge {{
        background-color: {COLOR_SUCCESS_SOFT};
        color: {COLOR_SUCCESS};
        border: 1px solid #A7F3D0;
        border-radius: 10px;
        padding: 2px 8px;
        font-size: 12px;
        font-weight: 600;
    }}
    QLabel#StatusPillEmpty {{
        background-color: #F1F5F9;
        color: {COLOR_TEXT_MUTED};
        border-radius: 10px;
        padding: 2px 8px;
        font-size: 12px;
        font-weight: 600;
    }}
    QLabel#StatusPillFar {{
        background-color: {COLOR_ACCENT_SOFT};
        color: {COLOR_ACCENT};
        border-radius: 10px;
        padding: 2px 8px;
        font-size: 12px;
        font-weight: 600;
    }}
    QLabel#StatusPillBoth {{
        background-color: {COLOR_SUCCESS_SOFT};
        color: {COLOR_SUCCESS};
        border-radius: 10px;
        padding: 2px 8px;
        font-size: 12px;
        font-weight: 600;
    }}

    /* Progress bar */
    QProgressBar {{
        background-color: #E2E8F0;
        border: none;
        border-radius: 4px;
        max-height: 7px;
        min-height: 7px;
        text-align: center;
    }}
    QProgressBar::chunk {{
        background-color: {COLOR_SUCCESS};
        border-radius: 4px;
    }}

    /* Checkboxes */
    QCheckBox {{
        spacing: 6px;
        font-size: 12px;
        color: #334155;
    }}

    /* Status bar */
    QStatusBar {{
        background-color: {COLOR_SURFACE};
        border-top: 1px solid {COLOR_BORDER};
        min-height: 26px;
    }}
    QStatusBar::item {{
        border: none;
    }}

    /* Clean thin scrollbars */
    QScrollBar:vertical {{
        background: transparent;
        width: 10px;
        margin: 2px;
    }}
    QScrollBar::handle:vertical {{
        background: #CBD5E1;
        border-radius: 4px;
        min-height: 28px;
    }}
    QScrollBar::handle:vertical:hover {{
        background: #94A3B8;
    }}
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
        height: 0px;
    }}
    QScrollBar:horizontal {{
        background: transparent;
        height: 10px;
        margin: 2px;
    }}
    QScrollBar::handle:horizontal {{
        background: #CBD5E1;
        border-radius: 4px;
        min-width: 28px;
    }}
    QScrollBar::handle:horizontal:hover {{
        background: #94A3B8;
    }}
    QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{
        width: 0px;
    }}
    """
