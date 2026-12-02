# -*- coding: utf-8 -*-
"""快捷鍵說明視窗。"""
import tkinter as tk
from tkinter import ttk

from .config import COLOR_ACCENT, SHORTCUTS


def show_help(root):
    win = tk.Toplevel(root)
    win.title("快捷鍵說明")
    win.transient(root)
    frm = ttk.Frame(win, padding=12)
    frm.pack(fill="both", expand=True)
    for i, (key, desc) in enumerate(SHORTCUTS):
        if not desc:
            ttk.Label(frm, text=key, font=("", 11, "bold"), foreground=COLOR_ACCENT).grid(
                row=i, column=0, columnspan=2, sticky="w", pady=(8, 2))
        else:
            ttk.Label(frm, text=key, font=("Consolas", 11)).grid(row=i, column=0, sticky="w", padx=(12, 16))
            ttk.Label(frm, text=desc).grid(row=i, column=1, sticky="w")
    n = len(SHORTCUTS)
    ttk.Label(frm, text="※ 游標在輸入框中時，單鍵快捷鍵不作用；按 Esc 回到檔案清單。",
              foreground="#5f6368").grid(row=n, column=0, columnspan=2, sticky="w", pady=(10, 0))
    ttk.Button(frm, text="關閉", command=win.destroy).grid(row=n + 1, column=1, sticky="e", pady=8)
    win.bind("<Escape>", lambda e: win.destroy())
    win.focus_set()
    return win
