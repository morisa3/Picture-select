# -*- coding: utf-8 -*-
"""與介面無關的小工具函式（含高速照片拍攝日期讀取快取）。"""
from __future__ import annotations

import datetime
import os
import re
import string

from openpyxl.utils import column_index_from_string
from PIL import Image

_EXIF_DATE_RE = re.compile(r"^(\d{4})[:\-/](\d{2})[:\-/](\d{2})")
_DATE_CACHE: dict[tuple[str, int, int], str] = {}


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


def list_drives():
    return [f"{d}:\\" for d in string.ascii_uppercase if os.path.exists(f"{d}:\\")]


def _parse_exif_date(raw) -> str | None:
    if not raw:
        return None
    m = _EXIF_DATE_RE.match(str(raw).strip())
    if not m:
        return None
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return datetime.date(y, mo, d).strftime("%Y-%m-%d")
    except ValueError:
        return None


def photo_date_str(path: str, stat_result=None) -> str:
    """讀取照片日期 YYYY-MM-DD（優先 EXIF 拍攝日期，無則退回檔案修改日期），並依檔況快取。"""
    try:
        st = stat_result if stat_result is not None else os.stat(path)
        key = (path, st.st_mtime_ns, st.st_size)
    except OSError:
        return "未知日期"

    cached = _DATE_CACHE.get(key)
    if cached is not None:
        return cached

    date_str = None
    try:
        with Image.open(path) as im:
            exif = im.getexif()
            if exif:
                # 優先讀取 Exif Sub-IFD 的 DateTimeOriginal (36867) / DateTimeDigitized (36868)
                sub = None
                try:
                    sub = exif.get_ifd(0x8769)
                except Exception:
                    sub = None
                for source in (sub, exif):
                    if not source:
                        continue
                    for tag in (36867, 36868, 306):
                        parsed = _parse_exif_date(source.get(tag))
                        if parsed:
                            date_str = parsed
                            break
                    if date_str:
                        break
    except Exception:
        pass

    if not date_str:
        try:
            date_str = datetime.date.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d")
        except Exception:
            date_str = "未知日期"

    if len(_DATE_CACHE) > 20000:
        _DATE_CACHE.clear()
    _DATE_CACHE[key] = date_str
    return date_str
