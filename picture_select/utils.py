# -*- coding: utf-8 -*-
"""與介面無關的小工具函式。"""
import datetime
import os
import re
import string
import tkinter as tk

from openpyxl.utils import column_index_from_string


def natural_key(s):
    """自然排序：IMG_2 排在 IMG_10 前面。"""
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


def shift_number(name, offset):
    """把檔名中「最後一段數字」加上 offset，保留前導 0。例: IMG_0099 +1 -> IMG_0100"""
    if not name:
        return None
    matches = list(re.finditer(r"\d+", name))
    if not matches:
        return None
    m = matches[-1]
    n = int(m.group()) + offset
    if n < 0:
        return None
    return name[: m.start()] + str(n).zfill(len(m.group())) + name[m.end():]


def parse_columns(spec):
    """'A:C, E, I-J' -> [1,2,3,5,9,10]；空字串回傳 None (代表全部)。"""
    spec = (spec or "").strip()
    if not spec:
        return None
    cols = []
    for part in re.split(r"[,，\s]+", spec):
        if not part:
            continue
        rng = re.split(r"[:\-~]", part)
        if len(rng) == 2:
            a, b = (column_index_from_string(x.strip().upper()) for x in rng)
            cols.extend(range(min(a, b), max(a, b) + 1))
        else:
            cols.append(column_index_from_string(part.strip().upper()))
    seen = set()
    return [c for c in cols if not (c in seen or seen.add(c))]


def col_index(letter):
    return column_index_from_string(str(letter).strip().upper())


def cell_text(v):
    """儲存格值 -> 顯示文字。"""
    if v is None:
        return ""
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m-%d %H:%M") if (v.hour or v.minute) else v.strftime("%Y-%m-%d")
    if isinstance(v, datetime.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def stem(path):
    """檔名去掉路徑與副檔名。"""
    return os.path.splitext(os.path.basename(path))[0]


def is_text_input(widget):
    """焦點在輸入框時，單鍵快捷鍵不作用。"""
    if isinstance(widget, str) or widget is None:
        return True  # 內部元件 (例如下拉選單)
    if isinstance(widget, (tk.Entry, tk.Spinbox)):
        return True
    if isinstance(widget, tk.Text):
        return str(widget.cget("state")) == "normal"
    return False


def list_drives():
    return [f"{d}:\\" for d in string.ascii_uppercase if os.path.exists(f"{d}:\\")]
