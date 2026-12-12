import ctypes
import os

import win32api
import win32con
import win32gui
import win32process
import pytest
from core import windows
from core.windows import is_taskbar_window, group_apps, AppWindow


@pytest.mark.parametrize("changes,expected", [
    ({}, True), ({"visible": False}, False), ({"cloaked": True}, False),
    ({"owner": 7}, False), ({"style": win32con.WS_EX_TOOLWINDOW}, False),
    ({"style": win32con.WS_EX_NOACTIVATE}, False),
    ({"owner": 7, "style": win32con.WS_EX_APPWINDOW}, True),
    ({"shell": True}, False),
])
def test_taskbar_window_rules(changes, expected):
    properties = dict(visible=True, owner=0, style=0, cloaked=False)
    properties.update(changes)
    assert bool(is_taskbar_window(**properties)) is expected


def test_multiwindow_same_executable_is_one_card_and_minimized_is_kept():
    windows = [AppWindow(1, 10, r"C:\Game.exe", "Game", False),
               AppWindow(2, 10, r"c:\GAME.exe", "Settings", True),
               AppWindow(3, 11, r"D:\Game.exe", "Other game", True)]
    apps = group_apps(windows)
    assert len(apps) == 2
    assert len(apps[0].windows) == 2
    assert apps[1].windows[0].minimized


def test_process_path_native_current_and_invalid_pids():
    assert os.path.samefile(windows.process_path(os.getpid()), win32api.GetModuleFileName(0))
    for pid in (None, 0, -1, 2**32 + os.getpid()):
        assert windows.process_path(pid) == ""


def test_process_path_retries_long_images_and_closes_handle(monkeypatch):
    calls = []
    path = "C:\\" + "subdirectory\\" * 45 + "game.exe"

    class Handle:
        def __int__(self):
            return 12

        def Close(self):
            calls.append("close")

    def query(handle, flags, buffer, size):
        calls.append(len(buffer))
        if len(buffer) <= len(path):
            ctypes.set_last_error(122)
            return False
        buffer.value = path
        return True

    monkeypatch.setattr(win32api, "OpenProcess", lambda *_: Handle())
    monkeypatch.setattr(windows, "_query_image", query)
    assert windows.process_path(1) == path
    assert calls == [512, 32768, "close"]


def test_controller_skips_unrelated_window_details_and_all_titles(monkeypatch):
    details = []

    def enumerate_windows(visit, context):
        for hwnd in (10, 20, 30, 40):
            visit(hwnd, context)

    monkeypatch.setattr(win32gui, "EnumWindows", enumerate_windows)
    monkeypatch.setattr(win32gui, "IsWindowVisible", lambda hwnd: hwnd != 10)
    monkeypatch.setattr(win32process, "GetWindowThreadProcessId",
                        lambda h: (1, {20: -1, 30: 111, 40: 333}[h]))
    monkeypatch.setattr(win32gui, "GetWindow", lambda h, _: details.append(h) or 0)
    monkeypatch.setattr(win32gui, "GetWindowLong", lambda *_: 0)
    monkeypatch.setattr(win32gui, "GetClassName", lambda _: "Game")
    monkeypatch.setattr(win32gui, "IsIconic", lambda _: True)
    monkeypatch.setattr(win32gui, "GetWindowText", lambda _: pytest.fail("unexpected title lookup"))
    monkeypatch.setattr(windows, "_cloaked", lambda _: False)
    monkeypatch.setattr(windows, "process_path", lambda pid: r"C:\Game.exe")
    result = windows.list_windows(target_pids={333}, read_titles=False)
    assert result == [AppWindow(40, 333, r"C:\Game.exe", "", True)]
    assert details == [40]
