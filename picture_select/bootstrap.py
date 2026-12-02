# -*- coding: utf-8 -*-
"""啟動前套件自動檢查與圖形化安裝精靈（僅使用 Python 標準函式庫）。"""
from __future__ import annotations

import importlib
import os
import platform
import queue
import site
import subprocess
import sys
import threading

REQUIRED = (
    ("PySide6.QtWidgets", "PySide6-Essentials"),
    ("PIL.Image", "pillow"),
    ("openpyxl", "openpyxl"),
)


def missing_packages_detail() -> list[tuple[str, str]]:
    """回傳 [(pip套件名, 匯入錯誤訊息), ...]。"""
    missing = []
    for mod_name, pip_name in REQUIRED:
        try:
            importlib.import_module(mod_name)
        except Exception as exc:
            missing.append((pip_name, f"{type(exc).__name__}: {exc}"))
    return missing


def missing_packages() -> list[str]:
    """回傳目前環境缺少或無法匯入的套件名稱清單（pip 名稱）。"""
    return [name for name, _ in missing_packages_detail()]


def _clear_cached_modules():
    """清除先前匯入失敗的快取模組，讓重裝後能重新載入。"""
    prefixes = ("PySide6", "shiboken6", "PIL", "openpyxl")
    for k in list(sys.modules):
        if k in prefixes or any(k.startswith(p + ".") for p in prefixes):
            sys.modules.pop(k, None)


def _python_cli_executable() -> str:
    """若以 pythonw.exe 執行，改用同目錄的 python.exe 以正確擷取 pip 輸出（仍配合 CREATE_NO_WINDOW 不開黑窗）。"""
    exe = sys.executable
    if sys.platform.startswith("win"):
        base = os.path.basename(exe).lower()
        if base == "pythonw.exe":
            cand = os.path.join(os.path.dirname(exe), "python.exe")
            if os.path.isfile(cand):
                return cand
    return exe


def _popen_kwargs() -> dict:
    kw = {
        "stdout": subprocess.PIPE,
        "stderr": subprocess.STDOUT,
        "text": True,
        "encoding": "utf-8",
        "errors": "replace",
    }
    if sys.platform.startswith("win") and hasattr(subprocess, "CREATE_NO_WINDOW"):
        kw["creationflags"] = subprocess.CREATE_NO_WINDOW
    return kw


def _run_stream(cmd: list[str], emit) -> tuple[int, str]:
    emit(f"> {' '.join(cmd)}\n")
    buf = []
    try:
        proc = subprocess.Popen(cmd, **_popen_kwargs())
    except Exception as exc:
        msg = f"無法執行命令：{exc}\n"
        emit(msg)
        return -1, msg

    assert proc.stdout is not None
    for line in proc.stdout:
        buf.append(line)
        emit(line)
    rc = proc.wait()
    return rc, "".join(buf)


def _refresh_sys_path():
    """安裝 --user 套件後，確保目前程序即可直接 import 新裝好的套件。"""
    _clear_cached_modules()
    importlib.invalidate_caches()
    try:
        user_site = site.getusersitepackages()
        if user_site and os.path.isdir(user_site):
            if user_site in sys.path:
                sys.path.remove(user_site)
            sys.path.insert(1, user_site)
    except Exception:
        pass


def _verify_in_subprocess(py: str) -> tuple[bool, str]:
    """用全新子程序驗證是否能正常 import，避免舊行程 sys.modules 干擾。"""
    code = "import PySide6.QtWidgets, PIL.Image, openpyxl"
    try:
        res = subprocess.run([py, "-c", code], **_popen_kwargs())
        return res.returncode == 0, (res.stdout or "").strip()
    except Exception as exc:
        return False, str(exc)


def _diagnose_failure(full_log: str) -> str:
    hints = []
    arch = platform.architecture()[0]
    ver = sys.version_info
    if arch == "32bit":
        hints.append("• 偵測到目前是 32 位元 Python，PySide6 僅支援 64 位元 Python，請改安裝 64-bit Python。")
    if ver < (3, 8):
        hints.append(f"• Python 版本過舊（{ver.major}.{ver.minor}），建議安裝 Python 3.10–3.12（64 位元）。")
    elif ver >= (3, 14):
        hints.append(f"• 目前為 Python {ver.major}.{ver.minor}，若 PySide6 尚未提供對應版本 wheel，建議改用 Python 3.11 或 3.12。")
    low = full_log.lower()
    if any(k in low for k in ("ssl", "certificate", "connection", "timed out", "getaddrinfo", "proxy")):
        hints.append("• 似乎為網路、SSL 憑證或公司 Proxy 連線問題，請確認網路連線或 Proxy 設定。")
    if "no matching distribution found" in low:
        hints.append("• 找不到符合目前 Python 版本的 PySide6 套件（常見原因：32 位元 Python 或 Python 版本過新/過舊）。")
    if "dll load failed" in low or "vcruntime" in low:
        hints.append("• 系統可能缺少 Microsoft Visual C++ Redistributable (x64)，請安裝最新版 VC++ 執行時期元件。")
    return "\n".join(hints)


def _install_worker(req_path: str, missing_info: list[tuple[str, str]], emit) -> tuple[bool, str]:
    py = _python_cli_executable()
    in_venv = sys.prefix != sys.base_prefix
    all_logs: list[str] = []

    def log(msg: str):
        all_logs.append(msg)
        emit(msg)

    missing_names = [n for n, _ in missing_info]
    log(f"Python 版本：{sys.version.split()[0]} ({platform.architecture()[0]})\n")
    log(f"直譯器路徑：{py}\n")
    log(f"異常/缺少套件：{', '.join(missing_names)}\n")
    for pkg, err in missing_info:
        log(f"  - {pkg} 匯入錯誤：{err}\n")
    log("-" * 52 + "\n")

    # 1. 確認 pip 是否存在，缺少則嘗試 ensurepip
    rc, _ = _run_stream([py, "-m", "pip", "--version"], log)
    if rc != 0:
        log("偵測到尚未啟用 pip，嘗試以 ensurepip 初始化…\n")
        _run_stream([py, "-m", "ensurepip", "--upgrade"], log)

    base_args = ["-r", req_path] if os.path.isfile(req_path) else list(missing_names)
    attempts = [[py, "-m", "pip", "install", "--disable-pip-version-check", *base_args]]
    if not in_venv:
        attempts.append([py, "-m", "pip", "install", "--disable-pip-version-check", "--user", *base_args])

    for idx, cmd in enumerate(attempts):
        if idx > 0:
            log("\n嘗試改用 --user 模式安裝…\n")
        rc, out = _run_stream(cmd, log)
        if rc == 0:
            ok_sub, _ = _verify_in_subprocess(py)
            if ok_sub:
                _refresh_sys_path()
                return True, "".join(all_logs)
        elif "externally-managed-environment" in out.lower():
            log("\n偵測到 externally-managed 環境，嘗試加上 --break-system-packages…\n")
            rc2, _ = _run_stream(
                [py, "-m", "pip", "install", "--disable-pip-version-check", "--break-system-packages", *base_args],
                log,
            )
            if rc2 == 0:
                ok_sub, _ = _verify_in_subprocess(py)
                if ok_sub:
                    _refresh_sys_path()
                    return True, "".join(all_logs)

    # 2. 自動修復 PySide6 分散安裝衝突（例如 PySide6_Essentials 在系統目錄、PySide6_Addons 在使用者目錄）
    ok_sub, sub_err = _verify_in_subprocess(py)
    if not ok_sub and "PySide6-Essentials" in missing_names:
        log("\n偵測到 PySide6 可能分散安裝於系統與使用者目錄（或檔案不完整），正在自動修復重裝…\n")
        if sub_err:
            log(f"驗證錯誤：{sub_err}\n")
        if in_venv:
            repair_cmd = [
                py, "-m", "pip", "install", "--disable-pip-version-check",
                "--force-reinstall", "PySide6-Essentials",
            ]
        else:
            # 使用 --user --ignore-installed 將 PySide6-Essentials 與 shiboken6 完整統一至高優先序使用者目錄
            repair_cmd = [
                py, "-m", "pip", "install", "--disable-pip-version-check",
                "--user", "--ignore-installed", "PySide6-Essentials",
            ]
        rc_rep, _ = _run_stream(repair_cmd, log)
        if rc_rep == 0:
            ok_sub, sub_err = _verify_in_subprocess(py)
            if ok_sub:
                _refresh_sys_path()
                return True, "".join(all_logs)

    if sub_err:
        log(f"\n最終驗證失敗：\n{sub_err}\n")
    return False, "".join(all_logs)


def ensure_dependencies(req_path: str, log_path: str) -> bool:
    """檢查必要套件；若缺少或損毀則跳出進度視窗自動安裝/修復，成功回傳 True。"""
    missing_info = missing_packages_detail()
    if not missing_info:
        return True

    missing_names = [n for n, _ in missing_info]

    try:
        import tkinter as tk
        from tkinter import ttk
    except Exception:
        ok, full_log = _install_worker(req_path, missing_info, lambda s: sys.stderr.write(s))
        if not ok:
            _write_log(log_path, full_log)
        return ok

    if sys.platform.startswith("win"):
        try:
            import ctypes

            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass

    root = tk.Tk()
    root.title("照片選取填表工具 — 自動安裝與修復套件")
    root.geometry("640x430")
    root.minsize(540, 360)
    root.configure(bg="#F3F5F8")

    frm = ttk.Frame(root, padding=14)
    frm.pack(fill="both", expand=True)

    title_lbl = ttk.Label(
        frm,
        text=f"正在自動安裝 / 修復套件：{', '.join(missing_names)}",
        font=("Microsoft JhengHei UI" if sys.platform.startswith("win") else "", 12, "bold"),
    )
    title_lbl.pack(anchor="w")

    sub_lbl = ttk.Label(
        frm,
        text="首次下載或修復 PySide6-Essentials 可能需要 20–50 秒，完成後會自動開啟程式，請稍候…",
        foreground="#475569",
        wraplength=600,
    )
    sub_lbl.pack(anchor="w", pady=(4, 10))

    bar = ttk.Progressbar(frm, mode="indeterminate")
    bar.pack(fill="x", pady=(0, 10))
    bar.start(12)

    log_frame = ttk.Frame(frm)
    log_frame.pack(fill="both", expand=True)
    text = tk.Text(
        log_frame,
        height=13,
        wrap="word",
        font=("Consolas" if sys.platform.startswith("win") else "Monospace", 9),
        bg="#0F172A",
        fg="#E2E8F0",
        relief="flat",
        padx=8,
        pady=6,
    )
    sb = ttk.Scrollbar(log_frame, orient="vertical", command=text.yview)
    text.configure(yscrollcommand=sb.set, state="disabled")
    text.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")

    hint_lbl = ttk.Label(frm, text="", foreground="#DC2626", wraplength=600, justify="left")
    hint_lbl.pack(anchor="w", pady=(8, 0))

    btn_row = ttk.Frame(frm)
    btn_row.pack(fill="x", pady=(8, 0))

    state = {"done": False, "ok": False, "log": ""}
    q: queue.Queue = queue.Queue()

    def copy_log():
        root.clipboard_clear()
        root.clipboard_append(state["log"])
        copy_btn.config(text="已複製錯誤訊息")

    copy_btn = ttk.Button(btn_row, text="複製錯誤訊息", command=copy_log)
    close_btn = ttk.Button(btn_row, text="關閉", command=root.destroy)

    def append_text(s: str):
        text.configure(state="normal")
        text.insert("end", s)
        text.see("end")
        text.configure(state="disabled")

    def worker():
        ok, full_log = _install_worker(req_path, missing_info, lambda s: q.put(("log", s)))
        q.put(("done", (ok, full_log)))

    def poll():
        while True:
            try:
                kind, payload = q.get_nowait()
            except queue.Empty:
                break
            if kind == "log":
                append_text(payload)
            elif kind == "done":
                ok, full_log = payload
                state["done"] = True
                state["ok"] = ok
                state["log"] = full_log
                bar.stop()
                if ok:
                    bar.configure(mode="determinate", maximum=100, value=100)
                    title_lbl.config(text="套件準備完成，正在啟動程式…")
                    sub_lbl.config(text="之後再次開啟會直接啟動，不需重新安裝。")
                    root.after(600, root.destroy)
                else:
                    _write_log(log_path, full_log)
                    title_lbl.config(text="自動安裝套件失敗")
                    sub_lbl.config(
                        text="請檢視下方錯誤訊息（完整紀錄已寫入 error.log），或手動在命令提示字元執行：\n"
                             "pip install --user --ignore-installed PySide6-Essentials pillow openpyxl"
                    )
                    diag = _diagnose_failure(full_log)
                    if diag:
                        hint_lbl.config(text=diag)
                    copy_btn.pack(side="left")
                    close_btn.pack(side="right")
                return
        if not state["done"]:
            root.after(80, poll)

    def on_close():
        if state["done"]:
            root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close)
    threading.Thread(target=worker, daemon=True).start()
    root.after(80, poll)
    root.mainloop()
    return state["ok"]


def _write_log(log_path: str, content: str):
    try:
        with open(log_path, "a", encoding="utf-8") as f:
            f.write("\n=== 自動安裝套件失敗 ===\n" + content + "\n")
    except Exception:
        pass
