from dataclasses import replace
from unittest.mock import Mock

import pytest

from core.service import GameState
from core.types import MuteMode
from ui.tray import Tray


class FakeWorker:
    def __init__(self, on_show):
        self.on_show = on_show
        self.stops = 0

    def start(self, library):
        self.library = library

    def sync(self, icons):
        self.icons = icons

    def stop(self):
        self.stops += 1


def make_tray(actions, **kwargs):
    return Tray(actions.select, actions.pause, actions.quit, actions.mode,
                actions.show, actions.toggle, actions.name_for,
                icon_factory=FakeWorker, **kwargs)


def test_library_left_click_and_menu_dispatch_and_shutdown():
    actions = Mock()
    tray = make_tray(actions)
    tray.start()
    worker = tray.icon
    tray.start()
    assert tray.icon is worker
    worker.on_show()
    show, select, separator, pause, quit_all = worker.library.menu()
    assert show.default and separator is None and pause.text == "暂停全部"
    for item in (show, select, pause, quit_all):
        item.action()
    assert actions.show.call_count == 2
    actions.select.assert_called_once_with()
    actions.pause.assert_called_once_with()
    actions.quit.assert_called_once_with()
    tray.sync({}, paused=True)
    assert worker.icons[""].menu()[3].text == "继续全部"
    tray.stop()
    tray.stop()
    assert worker.stops == 1 and tray.icon is None and not tray.paused


def test_game_menus_dispatch_for_the_right_exe_and_keep_snapshot():
    actions = Mock()
    actions.name_for.side_effect = lambda exe: exe.upper()
    tray = make_tray(actions, on_target_stop=actions.stop)
    a = GameState("a.exe", False, False, MuteMode.NOT_FOREGROUND)
    b = GameState("b.exe", True, False, MuteMode.MINIMIZED_ONLY)
    tray.sync({a.exe: a, b.exe: b})
    first, second = tray.games[a.exe], tray.games[b.exe]
    assert first.title == "A.EXE · 允许播放" and second.title == "B.EXE · 自动静音"
    tray.sync({b.exe: b})
    assert tray.games[b.exe] is second
    tray.sync({b.exe: replace(b, paused=True)}, paused=True)
    assert actions.name_for.call_count == 3
    actions.name_for.side_effect = AssertionError("Menu must not read configuration")
    paused = tray.games[b.exe].menu()
    assert paused[1].text == "已暂停"
    assert paused[2].text == "继续此游戏" and paused[2].action is None
    assert paused[-2].text == "继续全部"
    for spec, state in ((first, a), (second, b)):
        name, status, toggle, stop, rules, separator, *common = spec.menu()
        assert name.text == state.exe.upper() and name.action is status.action is None
        assert separator is None and common[0].default and common[-2].text == "暂停全部"
        toggle.action()
        actions.toggle.assert_called_with(state.exe)
        stop.action()
        actions.stop.assert_called_with(state.exe)
        for item, mode in zip(rules.children, ("not_foreground", "minimized_only", None), strict=True):
            assert item.checked == (state.mode.value == mode)
            item.action()
            actions.mode.assert_called_with(mode, state.exe)


def test_stop_unavailable_and_dismissed_games_hidden():
    actions = Mock()
    actions.name_for.return_value = "Game"
    tray = make_tray(actions)
    a = GameState("game.exe", False, True, MuteMode.NOT_FOREGROUND)
    tray.sync({a.exe: a})
    menu = tray.games[a.exe].menu()
    assert menu[3].action is None
    menu[2].action()
    actions.toggle.assert_called_once_with(a.exe)
    tray.sync({a.exe: replace(a, controlled=False)})
    assert not tray.games and not tray.states and set(tray.icon.icons) == {""}


def test_start_or_sync_failure_does_not_publish_new_state():
    actions = Mock()
    actions.name_for.return_value = "Game"
    tray = make_tray(actions)
    worker = Mock()
    tray.icon_factory = Mock(return_value=worker)
    worker.start.side_effect = PermissionError("denied")
    with pytest.raises(PermissionError):
        tray.start()
    assert tray.icon is None
    worker.start.side_effect = None
    worker.sync.side_effect = RuntimeError("unavailable")
    a = GameState("game.exe", False, False, MuteMode.NOT_FOREGROUND)
    with pytest.raises(RuntimeError):
        tray.sync({a.exe: a}, paused=True)
    assert not tray.games and not tray.states and not tray.paused
