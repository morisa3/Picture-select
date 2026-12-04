# -*- coding: utf-8 -*-
"""主視窗 (PySide6)：上下分層版型（上：檔案瀏覽 + 看圖 + 精簡操作區；下：全寬 Excel 表格）。"""
from __future__ import annotations

import datetime
import os

from openpyxl.utils import get_column_letter
from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import (
    QApplication,
    QFileDialog,
    QLabel,
    QMainWindow,
    QMessageBox,
    QSplitter,
    QStatusBar,
    QVBoxLayout,
    QWidget,
)

from .config import APP_TITLE, COLOR_ERROR, COLOR_SUCCESS, COLOR_TEXT_MUTED, COLOR_WARN, Config
from .dialogs import HelpDialog, RowEditDialog, SettingsDialog
from .excel_model import ExcelModel, coerce_cell_value
from .excel_table import ExcelTable
from .file_browser import FileBrowser
from .image_viewer import ImageViewer
from .keybindings import ShortcutFilter
from .ops_panel import OpsPanel
from .toolbar import Toolbar
from .utils import cell_text, col_index, parse_columns, shift_number


class MainWindow(QMainWindow):
    def __init__(self, config=None, auto_restore: bool = True):
        super().__init__()
        self.cfg = config or Config()
        self.model = ExcelModel()
        self.undo_stack = []  # [("cells", group) | ("insert_row", row_idx) | ("delete_row", snapshot)]
        self.used = {}
        self.backup_done = False

        self.far = col_index(self.cfg.get("far_col", "I"))
        self.near = col_index(self.cfg.get("near_col", "J"))
        self.offset = int(self.cfg.get("offset", 1))
        self.header_row = max(1, int(self.cfg.get("header_row", 1)))
        self.show_cols_spec = str(self.cfg.get("show_cols", ""))
        self.opts = {
            k: bool(self.cfg.get(k, default))
            for k, default in (
                ("auto_next_row", True),
                ("auto_next_img", True),
                ("backup", True),
                ("autosave", False),
            )
        }

        self.setWindowTitle(APP_TITLE)
        self.resize(int(self.cfg.get("win_w", 1440)), int(self.cfg.get("win_h", 880)))
        self.setMinimumSize(1024, 640)

        self._build_ui()
        self._connect_signals()
        self._sync_ui_from_settings()

        # 安裝全域快捷鍵過濾器
        self._shortcut_filter = ShortcutFilter(self)
        app = QApplication.instance()
        if app is not None:
            app.installEventFilter(self._shortcut_filter)

        if self.cfg.get("win_maximized"):
            self.showMaximized()

        QTimer.singleShot(0, self._apply_initial_splitters)
        if auto_restore:
            QTimer.singleShot(60, self._restore_session)

    # ================================================================ 介面建立
    def _build_ui(self):
        root = QWidget()
        self.setCentralWidget(root)
        root_lay = QVBoxLayout(root)
        root_lay.setContentsMargins(0, 0, 0, 0)
        root_lay.setSpacing(0)

        self.toolbar = Toolbar()
        root_lay.addWidget(self.toolbar)

        workspace = QWidget()
        ws_lay = QVBoxLayout(workspace)
        ws_lay.setContentsMargins(8, 8, 8, 6)
        ws_lay.setSpacing(0)

        self.vert_split = QSplitter(Qt.Vertical)
        self.vert_split.setChildrenCollapsible(False)

        self.top_split = QSplitter(Qt.Horizontal)
        self.top_split.setChildrenCollapsible(False)

        self.browser = FileBrowser()
        self.browser.setMinimumWidth(210)
        self.viewer = ImageViewer()
        self.viewer.setMinimumWidth(360)
        self.ops = OpsPanel()

        self.top_split.addWidget(self.browser)
        self.top_split.addWidget(self.viewer)
        self.top_split.addWidget(self.ops)
        self.top_split.setStretchFactor(0, 0)
        self.top_split.setStretchFactor(1, 1)
        self.top_split.setStretchFactor(2, 0)

        self.table = ExcelTable()
        self.table.setMinimumHeight(180)

        self.vert_split.addWidget(self.top_split)
        self.vert_split.addWidget(self.table)
        self.vert_split.setStretchFactor(0, 3)
        self.vert_split.setStretchFactor(1, 2)

        ws_lay.addWidget(self.vert_split, 1)
        root_lay.addWidget(workspace, 1)

        sb = QStatusBar()
        sb.setSizeGripEnabled(False)
        self.setStatusBar(sb)

        self.status_label = QLabel("就緒。按 Ctrl+O 開啟 Excel，雙擊表格可改字，或按 F1 查看快捷鍵。")
        self.status_label.setContentsMargins(8, 0, 8, 0)
        sb.addWidget(self.status_label, 1)

        self.autosave_label = QLabel("")
        self.autosave_label.setContentsMargins(6, 0, 6, 0)
        sb.addPermanentWidget(self.autosave_label)

        self.dirty_label = QLabel("")
        self.dirty_label.setContentsMargins(6, 0, 10, 0)
        sb.addPermanentWidget(self.dirty_label)

    def _connect_signals(self):
        self.toolbar.open_clicked.connect(self.open_excel)
        self.toolbar.save_clicked.connect(self.save_excel)
        self.toolbar.reload_clicked.connect(self.reload_excel)
        self.toolbar.sheet_changed.connect(self.load_sheet)
        self.toolbar.settings_clicked.connect(self.open_settings)
        self.toolbar.help_clicked.connect(self.show_help)

        self.browser.image_changed.connect(self._on_image_change)
        self.browser.status_message.connect(lambda m, err: self.set_status(m, error=err))
        self.browser.set_hidden_map(self.cfg.get("hidden_photos", {}))
        self.browser.set_locked_dates(self.cfg.get("date_locked", False), self.cfg.get("locked_dates", []))

        self.viewer.prev_requested.connect(self.browser.prev_image)
        self.viewer.next_requested.connect(self.browser.next_image)
        self.viewer.hide_requested.connect(self.browser.hide_current_image)

        self.table.row_changed.connect(self._on_row_change)
        self.table.lock_column_requested.connect(self._on_lock_column_requested)
        self.table.cell_edited.connect(self._on_cell_edited)
        self.table.edit_row_requested.connect(self.act_edit_row)
        self.table.insert_row_requested.connect(self.act_insert_row)
        self.table.duplicate_row_requested.connect(self.act_duplicate_row)
        self.table.delete_row_requested.connect(self.act_delete_row)

        self.ops.defect_clicked.connect(self.act_defect)
        self.ops.good_clicked.connect(self.act_good)
        self.ops.far_clicked.connect(self.act_far)
        self.ops.near_clicked.connect(self.act_near)
        self.ops.seq_clicked.connect(self.act_seq)
        self.ops.clear_clicked.connect(self.act_clear)
        self.ops.prev_row_clicked.connect(self.table.prev_row)
        self.ops.next_row_clicked.connect(self.table.next_row)
        self.ops.next_empty_clicked.connect(self.next_empty_row)
        self.ops.undo_clicked.connect(self.undo)
        self.ops.auto_next_row_toggled.connect(lambda v: self._set_opt("auto_next_row", v))
        self.ops.auto_next_img_toggled.connect(lambda v: self._set_opt("auto_next_img", v))

    def _apply_initial_splitters(self):
        total_w = max(self.top_split.width(), self.width() - 16)
        left_w = max(210, min(int(self.cfg.get("left_w", 250)), int(total_w * 0.30)))
        right_w = max(275, min(int(self.cfg.get("right_w", 295)), int(total_w * 0.32)))
        center_w = max(360, total_w - left_w - right_w)
        self.top_split.setSizes([left_w, center_w, right_w])

        total_h = max(self.vert_split.height(), self.height() - 90)
        ratio = float(self.cfg.get("top_ratio", 0.62))
        ratio = max(0.35, min(ratio, 0.78))
        top_h = int(total_h * ratio)
        self.vert_split.setSizes([top_h, max(180, total_h - top_h)])

    def _sync_ui_from_settings(self):
        far_letter = get_column_letter(self.far)
        near_letter = get_column_letter(self.near)
        self.toolbar.set_lock_summary(far_letter, near_letter, self.offset, self.show_cols_spec)
        self.ops.set_columns(self.far, self.near)
        self.ops.set_options(self.opts["auto_next_row"], self.opts["auto_next_img"])
        self._update_autosave_badge()

    def _set_opt(self, key: str, value: bool):
        self.opts[key] = bool(value)

    def _update_autosave_badge(self):
        if self.opts["autosave"]:
            self.autosave_label.setText("● 自動存檔已開啟")
            self.autosave_label.setStyleSheet(f"color: {COLOR_SUCCESS}; font-size: 12px; font-weight: 600;")
        else:
            self.autosave_label.setText("")

    # ================================================================ 啟動還原
    def _restore_session(self):
        folder = self.cfg.get("folder", "")
        self.browser.open_folder(
            folder if folder and os.path.isdir(folder) else os.path.expanduser("~"),
            record_history=False,
        )
        excel_path = self.cfg.get("excel", "")
        if excel_path and os.path.isfile(excel_path):
            self.open_excel(excel_path, sheet=self.cfg.get("sheet", ""))
        self.browser.focus_list()

    # ================================================================ 照片與列事件
    def _on_image_change(self, path, message=""):
        if path:
            self.viewer.load(path)
            nxt = self.browser.neighbor_path(1)
            if nxt:
                QTimer.singleShot(120, lambda p=nxt: self.viewer.preload(p))
        else:
            self.viewer.clear(message or "請在左側選擇照片")
        self._update_image_info()

    def _on_row_change(self, row):
        self.ops.show_row(self.model, row, self.far, self.near)

    def _update_image_info(self):
        name = self.browser.current_name()
        if name is None:
            self.viewer.set_meta(None, 0, 0, None, "")
            self.ops.show_preview_names(None, None, None)
            return
        b = self.browser
        self.viewer.set_meta(
            os.path.basename(b.current_path()),
            b.index,
            len(b.images),
            self.used.get(name),
            date_str=b.current_date(),
        )
        nxt = shift_number(name, self.offset)
        self.ops.show_preview_names(name, nxt, None if nxt is None else b.exists_in_folder(nxt))

    # ================================================================ Excel 載入與設定
    def open_excel(self, path=None, sheet=None):
        if not self._confirm_discard():
            return
        if not path:
            start = os.path.dirname(self.model.path or "") or self.browser.cwd or os.path.expanduser("~")
            path, _ = QFileDialog.getOpenFileName(
                self,
                "開啟 Excel",
                start,
                "Excel 活頁簿 (*.xlsx *.xlsm);;所有檔案 (*.*)",
            )
            if not path:
                return
        try:
            self.model.load(path)
        except Exception as exc:
            QMessageBox.critical(self, APP_TITLE, f"無法開啟 Excel：\n{exc}")
            return

        self.backup_done = False
        self.undo_stack.clear()
        self.ops.set_undo_enabled(False)

        sheets = self.model.sheet_names
        target_sheet = sheet if sheet in sheets else (sheets[0] if sheets else "")
        self.toolbar.set_file(self.model.filename, self.model.path, sheets, target_sheet)
        if target_sheet:
            self.load_sheet(target_sheet)
        self._update_dirty()
        self.set_status(f"已開啟 {path}")

    def reload_excel(self):
        """從硬碟重新載入目前開啟的 Excel 檔案（方便同步外部修改）。"""
        if not self.model.loaded or not self.model.path:
            self.set_status("尚未開啟 Excel", error=True)
            return
        if not os.path.isfile(self.model.path):
            QMessageBox.warning(self, APP_TITLE, f"找不到檔案：\n{self.model.path}")
            return
        keep_sheet = self.toolbar.sheet_combo.currentText()
        keep_row = self.table.current_row
        self.open_excel(self.model.path, sheet=keep_sheet)
        if keep_row and self.model.loaded:
            self.table.select(keep_row)
        self.set_status(f"已重新載入 {self.model.filename}  ({datetime.datetime.now():%H:%M:%S})")

    def load_sheet(self, sheet_name: str):
        if not self.model.loaded or not sheet_name:
            return
        try:
            self.model.select_sheet(sheet_name)
        except Exception as exc:
            QMessageBox.critical(self, APP_TITLE, f"無法讀取工作表：\n{exc}")
            return
        self._apply_table_settings(resize_cols=True)

    def _apply_table_settings(self, keep_row=None, resize_cols: bool = True):
        self._sync_ui_from_settings()
        show = parse_columns(self.show_cols_spec)
        if self.model.loaded:
            self.model.header_row = self.header_row
            self.model.ensure_size(self.model.header_row, max(self.far, self.near))
            self.table.build(self.model, show, self.far, self.near, keep_row=keep_row, resize_cols=resize_cols)
        self._rebuild_used()

    def open_settings(self):
        cur = {
            "header_row": self.header_row,
            "far_col": get_column_letter(self.far),
            "near_col": get_column_letter(self.near),
            "offset": self.offset,
            "show_cols": self.show_cols_spec,
            **self.opts,
        }
        dlg = SettingsDialog(cur, self)
        if dlg.exec() and dlg.values():
            v = dlg.values()
            self.header_row = max(1, int(v["header_row"]))
            self.far = col_index(v["far_col"])
            self.near = col_index(v["near_col"])
            self.offset = int(v["offset"])
            self.show_cols_spec = v["show_cols"]
            for k in ("auto_next_row", "auto_next_img", "backup", "autosave"):
                self.opts[k] = bool(v[k])
            self._apply_table_settings()
            self.set_status(
                f"已套用設定：遠照 {get_column_letter(self.far)} 欄、近照 {get_column_letter(self.near)} 欄、連號差 {self.offset:+d}"
            )

    def _on_lock_column_requested(self, role: str, col: int):
        if role == "far":
            if col == self.near:
                self.near = self.far
            self.far = col
        else:
            if col == self.far:
                self.far = self.near
            self.near = col
        self._apply_table_settings()
        self.set_status(
            f"已更新鎖定欄位：遠照 {get_column_letter(self.far)} 欄 · 近照 {get_column_letter(self.near)} 欄"
        )

    def _rebuild_used(self):
        self.used = self.model.used_names(self.far, self.near) if self.model.loaded else {}
        self.browser.set_used(self.used)
        self._update_image_info()

    def next_empty_row(self):
        result = self.table.next_empty()
        if result == "wrapped":
            self.set_status("已從頭搜尋下一個未填列")
        elif result == "none" and self.model.loaded:
            self.set_status("所有列的遠照欄都已填寫完成")

    # ================================================================ 填入與編輯共用
    def _ready(self, need_image: bool = True, need_row: bool = True) -> bool:
        if not self.model.loaded:
            self.set_status("請先開啟 Excel (Ctrl+O)", error=True)
        elif need_row and self.table.current_row is None:
            self.set_status("請先在下方表格中選擇資料列", error=True)
        elif need_image and self.browser.current_name() is None:
            self.set_status("請先在左側選擇一張照片", error=True)
        else:
            return True
        return False

    def _push_undo(self, action):
        self.undo_stack.append(action)
        del self.undo_stack[:-200]
        self.ops.set_undo_enabled(True)

    def _write(self, changes, msg: str, advance_row: bool = False, image_step: int = 0, warn: bool = False):
        """changes: [(row, col, value)]，視為單一可復原步驟。"""
        try:
            group = self.model.apply(changes)
        except ValueError as exc:
            QMessageBox.critical(self, APP_TITLE, str(exc))
            return

        self._push_undo(("cells", group))

        for r in {r for r, _, _ in changes}:
            self.table.refresh_row(r)
        self._rebuild_used()
        self._on_row_change(self.table.current_row)
        self._update_dirty()
        self.set_status(msg, warn=warn)

        if self.opts["autosave"]:
            self.save_excel(quiet=True)
        if advance_row and self.opts["auto_next_row"]:
            self.table.next_row()
        if image_step and self.opts["auto_next_img"]:
            self.browser.show_image(self.browser.index + image_step)

    # ================================================================ 照片填入動作
    def act_defect(self):
        """缺失：遠照 = 目前照片，近照 = 連號照片。"""
        if not self._ready():
            return
        name = self.browser.current_name()
        nxt = shift_number(name, self.offset)
        if nxt is None:
            self.set_status("檔名沒有數字，無法自動產生連號；請改用 F / N 分別填入", error=True)
            return
        r = self.table.current_row
        idx = self.browser.find(nxt)
        cur = self.browser.index
        step = (idx - cur + 1) if idx > cur else 1
        warn = not self.browser.exists_in_folder(nxt)
        self._write(
            [(r, self.far, name), (r, self.near, nxt)],
            f"第 {r} 列 缺失 → 遠照 {name}，近照 {nxt}"
            + ("  ⚠ 資料夾中找不到近照檔案，請確認" if warn else ""),
            advance_row=True,
            image_step=step,
            warn=warn,
        )

    def act_good(self):
        """良好 / 無法檢測：只填遠照，並清除近照。"""
        if not self._ready():
            return
        name, r = self.browser.current_name(), self.table.current_row
        changes = [(r, self.far, name)]
        if self.model.text(r, self.near):
            changes.append((r, self.near, None))
        self._write(
            changes,
            f"第 {r} 列 良好/無法檢測 → 遠照 {name}",
            advance_row=True,
            image_step=1,
        )

    def act_far(self):
        if self._ready():
            name, r = self.browser.current_name(), self.table.current_row
            self._write([(r, self.far, name)], f"第 {r} 列 遠照 ← {name}")

    def act_near(self):
        if self._ready():
            name, r = self.browser.current_name(), self.table.current_row
            self._write([(r, self.near, name)], f"第 {r} 列 近照 ← {name}")

    def act_seq(self):
        """連號：依本列遠照值 (若空則用目前照片) ± 連號差 填入近照。"""
        if not self._ready(need_image=False):
            return
        r = self.table.current_row
        base = self.model.text(r, self.far) or self.browser.current_name()
        nxt = shift_number(base, self.offset)
        if nxt is None:
            self.set_status("遠照值沒有數字，無法產生連號", error=True)
            return
        warn = not self.browser.exists_in_folder(nxt)
        self._write(
            [(r, self.near, nxt)],
            f"第 {r} 列 近照 ← 連號 {nxt}" + ("  ⚠ 資料夾中找不到此檔案" if warn else ""),
            warn=warn,
        )

    def act_clear(self):
        if self._ready(need_image=False):
            r = self.table.current_row
            self._write([(r, self.far, None), (r, self.near, None)], f"第 {r} 列 已清除遠照與近照")

    # ================================================================ Excel 即時編輯 / 插入 / 複製 / 刪除列
    def _on_cell_edited(self, row: int, col: int, new_text: str):
        """表格內雙擊 / F2 原地編輯後立即寫入 ExcelModel 並更新介面。"""
        if not self.model.loaded:
            return
        old_val = self.model.get(row, col)
        coerced = coerce_cell_value(new_text, old_value=old_val, force_text=(col in (self.far, self.near)))
        letter = get_column_letter(col)
        head = self.model.header(col)
        label = f"{letter} {head}".strip()
        disp = cell_text(coerced) or "(空)"
        self._write([(row, col, coerced)], f"已更新第 {row} 列 [{label}] → {disp}")

    def _dialog_columns(self, source_row: int | None = None, clear_photos: bool = False) -> list[tuple[int, str, str]]:
        cols = []
        for c in range(1, self.model.max_col + 1):
            head = self.model.header(c)
            if source_row is None or (clear_photos and c in (self.far, self.near)):
                val = ""
            else:
                val = cell_text(self.model.get(source_row, c))
            cols.append((c, head, val))
        return cols

    def act_edit_row(self):
        """開啟整列編輯表單，一次修改缺失敘述、評等、維修備註或任意欄位。"""
        if not self._ready(need_image=False):
            return
        r = self.table.current_row
        dlg = RowEditDialog(
            self._dialog_columns(source_row=r),
            far=self.far,
            near=self.near,
            title=f"編輯第 {r} 列欄位",
            ok_text="套用變更",
            subtitle="可直接修改缺失敘述（例如標記已維修）、評等、備註或照片名稱。",
            parent=self,
        )
        if not dlg.exec() or dlg.values() is None:
            return
        edited = dlg.values()
        changes = []
        for c, raw_text in edited.items():
            old_val = self.model.get(r, c)
            old_text = cell_text(old_val)
            if raw_text != old_text:
                coerced = coerce_cell_value(raw_text, old_value=old_val, force_text=(c in (self.far, self.near)))
                changes.append((r, c, coerced))
        if not changes:
            self.set_status(f"第 {r} 列無變更")
            return
        self._write(changes, f"已更新第 {r} 列（共修改 {len(changes)} 個欄位）")

    def act_insert_row(self, position: str = "below", open_dialog: bool = True):
        """在目前列下方/上方插入新列（繼承相鄰資料列格式）。"""
        if not self._ready(need_image=False, need_row=False):
            return
        cur = self.table.current_row
        if cur is None:
            target_row = max(self.model.header_row + 1, len(self.model.data) + 1)
            style_ref = len(self.model.data) if len(self.model.data) > self.model.header_row else None
        elif position == "above":
            target_row = max(self.model.header_row + 1, cur)
            style_ref = cur
        else:
            target_row = cur + 1
            style_ref = cur

        values_to_write = None
        if open_dialog:
            dlg = RowEditDialog(
                self._dialog_columns(source_row=None),
                far=self.far,
                near=self.near,
                title=f"在第 {target_row} 列插入新資料",
                ok_text="確定插入",
                subtitle="填寫新增缺失的欄位內容（也可先留空直接插入，之後再雙擊表格編輯）。",
                parent=self,
            )
            if not dlg.exec() or dlg.values() is None:
                return
            values_to_write = {}
            for c, raw_text in dlg.values().items():
                if raw_text.strip() != "":
                    values_to_write[c] = coerce_cell_value(
                        raw_text, old_value=None, force_text=(c in (self.far, self.near))
                    )

        self._commit_insert_row(target_row, values_to_write, style_ref, f"已於第 {target_row} 列插入新列")

    def act_duplicate_row(self):
        """複製目前列的欄位（清空遠照/近照）並在下方插入新列，適合同構件新增缺失。"""
        if not self._ready(need_image=False):
            return
        cur = self.table.current_row
        target_row = cur + 1
        dlg = RowEditDialog(
            self._dialog_columns(source_row=cur, clear_photos=True),
            far=self.far,
            near=self.near,
            title=f"複製第 {cur} 列並插入至第 {target_row} 列",
            ok_text="確定新增",
            subtitle="已帶入本列的位置、構件等欄位並清空遠/近照，修改缺失敘述即可快速新增。",
            parent=self,
        )
        if not dlg.exec() or dlg.values() is None:
            return
        values_to_write = {}
        for c, raw_text in dlg.values().items():
            if raw_text.strip() != "":
                old_sample = self.model.get(cur, c)
                values_to_write[c] = coerce_cell_value(
                    raw_text, old_value=old_sample, force_text=(c in (self.far, self.near))
                )
        self._commit_insert_row(target_row, values_to_write, cur, f"已複製第 {cur} 列並插入第 {target_row} 列")

    def _commit_insert_row(self, target_row: int, values: dict | None, style_ref: int | None, msg: str):
        try:
            self.model.insert_row(target_row, values=values, style_from_row=style_ref)
        except ValueError as exc:
            QMessageBox.critical(self, APP_TITLE, str(exc))
            return

        self._push_undo(("insert_row", target_row))
        # 若目前篩選在「已填」且新列未填照片，切回「全部」讓使用者立即看到新插入的列
        if self.table._filter_mode == "filled" and not (
            self.model.text(target_row, self.far) or self.model.text(target_row, self.near)
        ):
            self.table.set_filter_all()
        self._apply_table_settings(keep_row=target_row, resize_cols=False)
        self._update_dirty()
        self.set_status(msg)
        if self.opts["autosave"]:
            self.save_excel(quiet=True)

    def act_delete_row(self):
        """刪除目前選取列（有內容時先確認，並支援 Ctrl+Z 復原）。"""
        if not self._ready(need_image=False):
            return
        r = self.table.current_row
        has_content = any(self.model.text(r, c) for c in range(1, self.model.max_col + 1))
        if has_content:
            ans = QMessageBox.question(
                self,
                APP_TITLE,
                f"確定要刪除第 {r} 列嗎？\n（刪除後仍可按 Ctrl+Z 復原）",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if ans != QMessageBox.Yes:
                return
        try:
            snapshot = self.model.delete_row(r)
        except ValueError as exc:
            QMessageBox.critical(self, APP_TITLE, str(exc))
            return

        self._push_undo(("delete_row", snapshot))
        next_target = min(r, len(self.model.data)) if len(self.model.data) > self.model.header_row else None
        self._apply_table_settings(keep_row=next_target, resize_cols=False)
        self._update_dirty()
        self.set_status(f"已刪除第 {r} 列（可按 Ctrl+Z 復原）")
        if self.opts["autosave"]:
            self.save_excel(quiet=True)

    # ================================================================ 復原
    def undo(self):
        if not self.undo_stack:
            self.set_status("沒有可復原的動作")
            return
        kind, payload = self.undo_stack.pop()
        self.ops.set_undo_enabled(bool(self.undo_stack))

        if kind == "cells":
            self.model.apply([(r, c, old) for r, c, old in reversed(payload)])
            for r, _, _ in payload:
                self.table.refresh_row(r)
            self._rebuild_used()
            self.table.select(payload[0][0])
            msg = f"已復原第 {payload[0][0]} 列的欄位修改"
        elif kind == "insert_row":
            row_idx = payload
            try:
                self.model.delete_row(row_idx)
            except ValueError as exc:
                QMessageBox.critical(self, APP_TITLE, f"無法復原插入列：\n{exc}")
                return
            keep = min(row_idx, len(self.model.data)) if len(self.model.data) > self.model.header_row else None
            self._apply_table_settings(keep_row=keep, resize_cols=False)
            msg = f"已復原插入第 {row_idx} 列"
        elif kind == "delete_row":
            snapshot = payload
            try:
                self.model.restore_row(snapshot)
            except ValueError as exc:
                QMessageBox.critical(self, APP_TITLE, f"無法復原刪除列：\n{exc}")
                return
            self._apply_table_settings(keep_row=snapshot["row_idx"], resize_cols=False)
            msg = f"已復原刪除的第 {snapshot['row_idx']} 列"
        else:
            return

        self._update_dirty()
        self.set_status(msg)
        if self.opts["autosave"]:
            self.save_excel(quiet=True)

    # ================================================================ 儲存 / 關閉
    def save_excel(self, quiet: bool = False) -> bool:
        if not self.model.loaded:
            self.set_status("尚未開啟 Excel", error=True)
            return False
        try:
            self.model.save(backup=self.opts["backup"] and not self.backup_done)
            self.backup_done = True
        except PermissionError:
            QMessageBox.critical(
                self,
                APP_TITLE,
                "無法寫入檔案！\n檔案可能正在 Excel 中開啟，請先關閉 Excel 後再儲存。",
            )
            return False
        except Exception as exc:
            QMessageBox.critical(self, APP_TITLE, f"儲存失敗：\n{exc}")
            return False
        self._update_dirty()
        if not quiet:
            self.set_status(f"已儲存 {self.model.path}  ({datetime.datetime.now():%H:%M:%S})")
        return True

    def _update_dirty(self):
        dirty = self.model.dirty
        self.toolbar.set_dirty(dirty)
        if dirty:
            self.dirty_label.setText("● 尚未儲存")
            self.dirty_label.setStyleSheet(f"color: {COLOR_ERROR}; font-size: 12px; font-weight: 700;")
        else:
            self.dirty_label.setText("")
        suffix = f" — {self.model.filename}" if self.model.path else ""
        self.setWindowTitle(("* " if dirty else "") + APP_TITLE + suffix)

    def _confirm_discard(self) -> bool:
        if not self.model.dirty:
            return True
        btn = QMessageBox.question(
            self,
            APP_TITLE,
            "Excel 有尚未儲存的變更，要先儲存嗎？",
            QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel,
            QMessageBox.Yes,
        )
        if btn == QMessageBox.Cancel:
            return False
        return self.save_excel() if btn == QMessageBox.Yes else True

    def _save_config(self):
        c = self.cfg
        c["win_maximized"] = self.isMaximized()
        if not self.isMaximized():
            c["win_w"] = self.width()
            c["win_h"] = self.height()

        top_sizes = self.top_split.sizes()
        if len(top_sizes) == 3 and sum(top_sizes) > 0:
            c["left_w"] = top_sizes[0]
            c["right_w"] = top_sizes[2]
        v_sizes = self.vert_split.sizes()
        if len(v_sizes) == 2 and sum(v_sizes) > 0:
            c["top_ratio"] = round(v_sizes[0] / sum(v_sizes), 3)

        date_locked, locked_dates = self.browser.get_locked_dates()
        c.update(
            folder=self.browser.cwd or "",
            excel=self.model.path or "",
            sheet=self.toolbar.sheet_combo.currentText(),
            header_row=self.header_row,
            far_col=get_column_letter(self.far),
            near_col=get_column_letter(self.near),
            offset=self.offset,
            show_cols=self.show_cols_spec,
            hidden_photos=self.browser.get_hidden_map(),
            date_locked=date_locked,
            locked_dates=locked_dates,
            **self.opts,
        )
        c.save()

    def closeEvent(self, event):
        if self._confirm_discard():
            self._save_config()
            event.accept()
        else:
            event.ignore()

    # ================================================================ 狀態列與說明
    def set_status(self, msg: str, error: bool = False, warn: bool = False):
        self.status_label.setText(msg)
        if error:
            color = COLOR_ERROR
            weight = "600"
        elif warn:
            color = COLOR_WARN
            weight = "600"
        else:
            color = COLOR_TEXT_MUTED
            weight = "400"
        self.status_label.setStyleSheet(f"color: {color}; font-size: 12px; font-weight: {weight};")

    def show_help(self):
        HelpDialog(self).exec()
