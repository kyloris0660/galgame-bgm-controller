"""Taskbar-style discovery: visible top-level application windows, not processes.

Pinned but closed apps are not tasks. Tool, owned, no-activate, shell and
DWM-cloaked windows are excluded; WS_EX_APPWINDOW can opt an owned window in.
"""
import ctypes
from ctypes import wintypes
from dataclasses import dataclass
import os

import win32api
import win32con
import win32gui
import win32process

from .paths import exe_key


_query_image = ctypes.WinDLL("kernel32", use_last_error=True).QueryFullProcessImageNameW
_query_image.argtypes = (wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, wintypes.LPDWORD)
_query_image.restype = wintypes.BOOL


def process_path(pid):
    """Fresh Win32 image path, or empty on failure. Never infer it from argv."""
    if not pid or not 0 < pid <= 0xFFFFFFFF:
        return ""
    try:
        handle = win32api.OpenProcess(win32con.PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    except (OSError, win32api.error, OverflowError):
        return ""
    try:
        for capacity in (512, 32768):
            size = wintypes.DWORD(capacity)
            buffer = ctypes.create_unicode_buffer(capacity)
            if _query_image(int(handle), 0, buffer, ctypes.byref(size)):
                return buffer.value
            if ctypes.get_last_error() != 122:  # ERROR_INSUFFICIENT_BUFFER
                break
        return ""
    finally:
        handle.Close()


@dataclass(frozen=True)
class AppWindow:
    hwnd: int
    pid: int
    exe: str
    title: str
    minimized: bool


@dataclass(frozen=True)
class TaskbarApp:
    exe: str
    title: str
    windows: tuple[AppWindow, ...]


def is_taskbar_window(*, visible, owner, style, cloaked, shell=False):
    if not visible or cloaked or shell or style & win32con.WS_EX_TOOLWINDOW:
        return False
    if style & win32con.WS_EX_APPWINDOW:
        return True
    return not owner and not style & win32con.WS_EX_NOACTIVATE


def _cloaked(hwnd):
    value = ctypes.c_int()
    result = ctypes.windll.dwmapi.DwmGetWindowAttribute(
        ctypes.c_void_p(hwnd), 14, ctypes.byref(value), ctypes.sizeof(value))
    return result == 0 and bool(value.value)


def list_windows(*, target_pids=None, read_titles=True):
    """List taskbar windows; the controller only needs its own targets' state."""
    windows = []
    paths = {}
    own_pid = os.getpid()

    def visit(hwnd, _):
        try:
            if not win32gui.IsWindowVisible(hwnd):
                return
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            if not pid or pid < 0 or pid == own_pid:
                return
            if target_pids is not None and pid not in target_pids:
                return
            if not is_taskbar_window(
                visible=True,
                owner=win32gui.GetWindow(hwnd, win32con.GW_OWNER),
                style=win32gui.GetWindowLong(hwnd, win32con.GWL_EXSTYLE),
                cloaked=False,
                shell=win32gui.GetClassName(hwnd) in {"Shell_TrayWnd", "Shell_SecondaryTrayWnd", "Progman", "WorkerW"},
            ) or _cloaked(hwnd):
                return
            if pid not in paths:
                paths[pid] = process_path(pid)
            if paths[pid]:
                title = win32gui.GetWindowText(hwnd) if read_titles else ""
                windows.append(AppWindow(hwnd, pid, paths[pid], title, bool(win32gui.IsIconic(hwnd))))
        except (ValueError, OSError, win32gui.error):
            return  # A window may disappear while being inspected.

    win32gui.EnumWindows(visit, None)
    return windows


def group_apps(windows):
    grouped = {}
    for window in windows:
        grouped.setdefault(exe_key(window.exe), []).append(window)
    return [TaskbarApp(items[0].exe, items[0].title, tuple(items)) for items in grouped.values()]


def taskbar_apps():
    return group_apps(list_windows())
