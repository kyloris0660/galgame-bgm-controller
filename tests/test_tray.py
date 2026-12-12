"""Use real hidden HWNDs, HICONs and HMENUs, without publishing any icons."""
import threading

import pytest
import win32con as wc
import win32gui as gui

from core.service import GameState
from core.types import MuteMode
from ui.tray import Tray


A = GameState("a.exe", False, False, MuteMode.NOT_FOREGROUND)
B = GameState("b.exe", True, False, MuteMode.MINIMIZED_ONLY)


def make_tray(clicks=None):
    def clicked():
        if clicks is not None:
            clicks.append(threading.current_thread())

    return Tray(lambda: None, lambda: None, lambda: None, lambda *_: None,
                clicked, lambda _: None, lambda x: x)


@pytest.fixture
def shell(monkeypatch):
    notifications = []

    def record(command, data):
        notifications.append((command, data, threading.current_thread()))

    monkeypatch.setattr(gui, "Shell_NotifyIcon", record)
    return notifications


def test_shared_thread_updates_only_changed_icons_and_stops(monkeypatch, shell):
    tray = make_tray()
    monkeypatch.setattr(gui, "CreatePopupMenu", lambda: pytest.fail("menus must be lazy"))
    tray.start()
    worker = tray.icon
    hwnd = worker.hwnd
    try:
        tray.sync({"a.exe": A, "b.exe": B})
        assert set(tray.games) == {"a.exe", "b.exe"}
        assert [op for op, *_ in shell] == [gui.NIM_ADD] * 3 + [gui.NIM_DELETE]
        library, first, second = [data[1] for _, data, _ in shell[:3]]
        assert len({library, first, second}) == 3 and shell[-1][1][1] == library
        tray.sync({"a.exe": A, "b.exe": B})
        assert len(shell) == 4
        changed = GameState("a.exe", True, False, A.mode)
        tray.sync({"a.exe": changed, "b.exe": B})
        assert shell[-1][0] == gui.NIM_MODIFY and shell[-1][1][1] == first
        assert "自动静音" in shell[-1][1][-1]
        tray.sync({"b.exe": B})
        assert shell[-1][0] == gui.NIM_DELETE and shell[-1][1][1] == first
        tray.sync({"a.exe": A, "b.exe": B})
        assert shell[-1][0] == gui.NIM_ADD and shell[-1][1][1] != first
        tray.sync({})
        assert [op for op, *_ in shell[-3:]] == [gui.NIM_ADD, gui.NIM_DELETE, gui.NIM_DELETE]
    finally:
        tray.stop()
        tray.stop()
    assert shell[-1][0] == gui.NIM_DELETE
    assert all(data[0] == hwnd and thread is worker.thread for _, data, thread in shell)
    assert not worker.thread.is_alive() and not gui.IsWindow(hwnd)
    assert tray.icon is None and not tray.games


@pytest.mark.parametrize("raises", [True, False])
def test_start_denied_is_synchronous_and_releases_window_and_icon(monkeypatch, raises):
    tray = make_tray()
    captured, released = [], []
    original = gui.DestroyIcon

    def denied(command, data):
        captured.append((data[0], data[4], threading.current_thread()))
        if raises:
            raise PermissionError("access denied")
        return False

    def destroy(icon):
        released.append(icon)
        return original(icon)

    monkeypatch.setattr(gui, "DestroyIcon", destroy)
    monkeypatch.setattr(gui, "Shell_NotifyIcon", denied)
    with pytest.raises(RuntimeError, match="Windows"):
        tray.start()
    [(hwnd, icon, thread)] = captured
    assert tray.icon is None and not thread.is_alive()
    assert not gui.IsWindow(hwnd) and released == [icon]
    tray.stop()


def test_explorer_restart_readds_only_live_icons_and_clicks_use_worker(monkeypatch, shell):
    clicks = []
    tray = make_tray(clicks)
    tray.sync({"a.exe": A})
    worker = tray.icon
    try:
        game = shell[1][1]
        gui.SendMessage(worker.hwnd, worker._restart, 0, 0)
        assert len(shell) == 4 and shell[-1][:2] == (gui.NIM_ADD, game)
        uid, callback = game[1], game[3]
        gui.SendMessage(worker.hwnd, callback, uid, wc.WM_LBUTTONUP)
        assert clicks == [worker.thread]

        # Build and destroy a real native popup but do not show it, move focus
        # or inspect the user's actual cursor.
        monkeypatch.setattr(gui, "GetCursorPos", lambda: (0, 0))
        monkeypatch.setattr(gui, "SetForegroundWindow", lambda *_: None)
        displayed = []

        def choose_open(menu, *_):
            displayed.append(menu)
            return gui.GetMenuDefaultItem(menu, False, 0)

        monkeypatch.setattr(gui, "TrackPopupMenu", choose_open)
        gui.SendMessage(worker.hwnd, callback, uid, wc.WM_RBUTTONUP)
        assert len(displayed) == 1 and clicks == [worker.thread] * 2
        tray.sync({})
        gui.SendMessage(worker.hwnd, callback, uid, wc.WM_LBUTTONUP)
        assert clicks == [worker.thread] * 2
    finally:
        tray.stop()


def test_failed_replacement_keeps_management_icon_and_can_retry(monkeypatch, shell):
    tray = make_tray()
    tray.start()
    try:
        with monkeypatch.context() as patch:
            patch.setattr(gui, "Shell_NotifyIcon", lambda *_: False)
            with pytest.raises(RuntimeError):
                tray.sync({"a.exe": A})
            assert set(tray.icon._icons) == {""} and not tray.games
        tray.sync({"a.exe": A})
        assert set(tray.icon._icons) == {"a.exe"}
    finally:
        tray.stop()


def test_hidden_window_close_and_failed_sync_do_not_orphan_the_pump(monkeypatch, shell):
    tray = make_tray()
    tray.start()
    worker = tray.icon
    try:
        gui.SendMessage(worker.hwnd, wc.WM_CLOSE, 0, 0)
        assert worker.thread.is_alive() and gui.IsWindow(worker.hwnd)
        with monkeypatch.context() as patch:
            patch.setattr(gui, "SendMessageTimeout", lambda *_: (0, 0))
            with pytest.raises(RuntimeError, match="超时"):
                tray.sync({"a.exe": A})
            assert worker._request is None
        tray.sync({"a.exe": A})
        assert set(worker._icons) == {"a.exe"}
    finally:
        tray.stop()
    assert not worker.thread.is_alive()
