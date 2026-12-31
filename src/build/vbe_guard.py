# -*- coding: utf-8 -*-
"""监测并自动关闭测试/构建用 Word 实例弹出的 VBA 编译错误对话框。"""
from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
import subprocess
import threading
import time


def _winword_pids() -> set[int]:
    """返回当前所有 WINWORD.EXE 进程 PID。"""
    try:
        out = subprocess.check_output(
            ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
            text=True,
            stderr=subprocess.DEVNULL,
        )
    except Exception:
        return set()
    pids: set[int] = set()
    for line in out.splitlines():
        parts = [p.strip('"') for p in line.split('","')]
        if len(parts) >= 2 and parts[0].lower() == "winword.exe" and parts[1].isdigit():
            pids.add(int(parts[1]))
    return pids


def launch_word():
    """启动独立的隐藏 Word 实例并返回 (app, pid)。"""
    import win32com.client as win32

    before = _winword_pids()
    app = win32.DispatchEx("Word.Application")
    app.Visible = False
    app.DisplayAlerts = 0
    after = _winword_pids()
    new_pids = after - before
    pid = next(iter(new_pids), None)
    return app, pid


def _terminate_pid(pid: int) -> None:
    """强制结束指定 PID 的测试/构建用 Word 进程。"""
    PROCESS_TERMINATE = 0x0001
    handle = ctypes.windll.kernel32.OpenProcess(PROCESS_TERMINATE, False, pid)
    if handle:
        try:
            ctypes.windll.kernel32.TerminateProcess(handle, 1)
        finally:
            ctypes.windll.kernel32.CloseHandle(handle)


def _find_vbe_dialog(pid: int) -> str | None:
    """若目标 Word 进程弹出了可见的 VBA 错误对话框，返回其错误文字。"""
    user32 = ctypes.windll.user32
    enum_proc = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
    found: list[str] = []
    vbe_titles: list[str] = []

    def enum_cb(hwnd, _):
        if not user32.IsWindowVisible(hwnd):
            return True
        win_pid = wt.DWORD(0)
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(win_pid))
        if win_pid.value != pid:
            return True
        cls = ctypes.create_unicode_buffer(256)
        user32.GetClassNameW(hwnd, cls, 256)
        length = user32.GetWindowTextLengthW(hwnd)
        title_buf = ctypes.create_unicode_buffer(length + 1)
        user32.GetWindowTextW(hwnd, title_buf, length + 1)
        title = title_buf.value

        if cls.value == "wndclass_desked_gsk":
            vbe_titles.append(title)
            return True
        if cls.value == "#32770":
            texts: list[str] = []

            def child_cb(ch, _):
                l2 = user32.GetWindowTextLengthW(ch)
                if l2 > 0:
                    b2 = ctypes.create_unicode_buffer(l2 + 1)
                    user32.GetWindowTextW(ch, b2, l2 + 1)
                    if b2.value not in ("确定", "OK", "帮助", "Help", "结束", "调试", "End", "Debug", "取消", "Cancel"):
                        texts.append(b2.value)
                return True

            user32.EnumChildWindows(hwnd, enum_proc(child_cb), 0)
            found.append(f"{title}: {' | '.join(texts[:8])}")
        return True

    user32.EnumWindows(enum_proc(enum_cb), 0)
    if found:
        detail = "; ".join(found)
        if vbe_titles:
            detail += f" ({'; '.join(vbe_titles)})"
        return detail
    return None


class VbeDialogGuard:
    """后台监测指定 Word 进程的 VBE 错误弹窗；一旦发现立即读取并关闭该进程。"""

    def __init__(self, pid: int | None, interval: float = 0.25) -> None:
        self.pid = pid
        self.interval = interval
        self.error: str | None = None
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None

    def _run(self) -> None:
        if self.pid is None:
            return
        while not self._stop.is_set():
            msg = _find_vbe_dialog(self.pid)
            if msg:
                self.error = msg
                _terminate_pid(self.pid)
                return
            self._stop.wait(self.interval)

    def __enter__(self) -> "VbeDialogGuard":
        if self.pid is not None:
            self._thread = threading.Thread(target=self._run, daemon=True)
            self._thread.start()
        return self

    def __exit__(self, *exc) -> bool:
        self._stop.set()
        if self._thread is not None:
            self._thread.join(timeout=1.0)
        return False


def compile_vba_project(app, doc) -> None:
    """在 VBE 中触发全工程编译，提前暴露未调用过程的编译错误。"""
    vbe = app.VBE
    vbe.ActiveVBProject = doc.VBProject
    # 1 = msoControlButton, 578 = Debug -> Compile <Project>
    cmd = vbe.CommandBars.FindControl(1, 578)
    if cmd is not None and cmd.Enabled:
        cmd.Execute()
    try:
        vbe.MainWindow.Visible = False
    except Exception:
        pass
