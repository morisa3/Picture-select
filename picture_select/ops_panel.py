# -*- coding: utf-8 -*-
"""右側操作區：目前列資訊、將填入的照片、列內容、動作按鈕、選項。"""
import tkinter as tk
from tkinter import ttk

from openpyxl.utils import get_column_letter

from .config import COLOR_ERROR, COLOR_USED_FILE, COLOR_WARN
from .utils import cell_text


class OpsPanel(ttk.Frame):
    """
    actions: dict，鍵為 defect/good/far/near/seq/clear/prev_row/next_row/next_empty/undo
    options: [(標籤, BooleanVar), ...]
    """

    def __init__(self, master, actions, options):
        super().__init__(master)
        self.row_var = tk.StringVar(value="—")
        self.far_val = tk.StringVar()
        self.near_val = tk.StringVar()
        self.cur_name = tk.StringVar(value="—")
        self.next_name = tk.StringVar(value="—")
        self._build(actions, options)

    def _build(self, a, options):
        pad = {"padx": 6, "pady": 2}
        head = ttk.Frame(self)
        head.pack(fill="x", **pad)
        ttk.Label(head, text="目前列：").pack(side="left")
        ttk.Label(head, textvariable=self.row_var, style="Big.TLabel").pack(side="left")

        vals = ttk.LabelFrame(self, text="本列已填")
        vals.pack(fill="x", **pad)
        self.far_title = ttk.Label(vals, text="遠照")
        self.far_title.grid(row=0, column=0, sticky="w", padx=4)
        ttk.Label(vals, textvariable=self.far_val, style="Name.TLabel").grid(row=0, column=1, sticky="w")
        self.near_title = ttk.Label(vals, text="近照")
        self.near_title.grid(row=1, column=0, sticky="w", padx=4)
        ttk.Label(vals, textvariable=self.near_val, style="Name.TLabel").grid(row=1, column=1, sticky="w")

        cur = ttk.LabelFrame(self, text="將填入")
        cur.pack(fill="x", **pad)
        ttk.Label(cur, text="目前照片").grid(row=0, column=0, sticky="w", padx=4)
        ttk.Label(cur, textvariable=self.cur_name, style="Name.TLabel").grid(row=0, column=1, sticky="w")
        ttk.Label(cur, text="連號照片").grid(row=1, column=0, sticky="w", padx=4)
        self.next_label = ttk.Label(cur, textvariable=self.next_name, font=("", 11, "bold"))
        self.next_label.grid(row=1, column=1, sticky="w")

        detail = ttk.LabelFrame(self, text="本列內容 (缺失敘述)")
        detail.pack(fill="both", expand=True, **pad)
        self.detail = tk.Text(detail, height=8, wrap="word", font=("", 11), relief="flat",
                              background="#fafafa", takefocus=0)
        self.detail.pack(fill="both", expand=True)
        self.detail.tag_configure("key", foreground="#5f6368")
        self.detail.tag_configure("lock", foreground="#0b57d0", font=("", 11, "bold"))
        self.detail.configure(state="disabled")

        act = ttk.LabelFrame(self, text="填入動作")
        act.pack(fill="x", **pad)
        act.columnconfigure((0, 1), weight=1)
        ttk.Button(act, text="缺失：遠照 + 連號近照  [Space]", style="Accent.TButton",
                   command=a["defect"], takefocus=0).grid(row=0, column=0, columnspan=2, sticky="ew", pady=2)
        ttk.Button(act, text="良好 / 無法檢測：只填遠照  [G]", style="Accent.TButton",
                   command=a["good"], takefocus=0).grid(row=1, column=0, columnspan=2, sticky="ew", pady=2)
        btns = [
            ("填入遠照 [F]", "far"), ("填入近照 [N]", "near"),
            ("連號→近照 [L]", "seq"), ("清除本列 [Del]", "clear"),
            ("◀ 上一列 [W]", "prev_row"), ("下一列 [S] ▶", "next_row"),
            ("下一個未填 [U]", "next_empty"), ("復原 [Ctrl+Z]", "undo"),
        ]
        for i, (text, key) in enumerate(btns):
            ttk.Button(act, text=text, command=a[key], takefocus=0).grid(
                row=2 + i // 2, column=i % 2, sticky="ew", padx=1, pady=1)

        opt = ttk.LabelFrame(self, text="選項")
        opt.pack(fill="x", **pad)
        for text, var in options:
            ttk.Checkbutton(opt, text=text, variable=var, takefocus=0).pack(anchor="w")

    # -- 更新顯示 ---------------------------------------------------------
    def set_columns(self, far, near):
        self.far_title.config(text=f"遠照 ({get_column_letter(far)})")
        self.near_title.config(text=f"近照 ({get_column_letter(near)})")

    def show_names(self, cur, nxt, found):
        """found: True=資料夾有連號檔, False=找不到, None=無法產生連號。"""
        self.cur_name.set(cur or "—")
        if cur is None:
            self.next_name.set("—")
        elif nxt is None:
            self.next_name.set("(檔名無數字)")
            self.next_label.config(foreground=COLOR_ERROR)
        elif found:
            self.next_name.set(nxt)
            self.next_label.config(foreground=COLOR_USED_FILE)
        else:
            self.next_name.set(nxt + "  (資料夾中找不到)")
            self.next_label.config(foreground=COLOR_WARN)

    def show_row(self, model, r, far, near):
        d = self.detail
        d.configure(state="normal")
        d.delete("1.0", "end")
        if r is None or model is None or not model.loaded:
            self.row_var.set("—")
            self.far_val.set("")
            self.near_val.set("")
        else:
            self.row_var.set(f"第 {r} 列")
            self.far_val.set(cell_text(model.get(r, far)) or "(空)")
            self.near_val.set(cell_text(model.get(r, near)) or "(空)")
            for c in range(1, model.max_col + 1):
                v = cell_text(model.get(r, c))
                if not v and c not in (far, near):
                    continue
                d.insert("end", f"{get_column_letter(c)} {model.header(c)}：", "key")
                d.insert("end", (v or "(空)") + "\n", "lock" if c in (far, near) else ())
        d.configure(state="disabled")
