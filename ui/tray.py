from functools import partial

from .native_tray import IconSpec, MenuItem, NativeTray
from .theme import MODE_LABELS


def state_label(state):
    if not state.controlled:
        return "本次已停止"
    return "已暂停" if state.paused else ("自动静音" if state.muted else "允许播放")


class Tray:
    """Publish immutable icon descriptions to one shared native tray worker."""

    def __init__(self, on_select, on_pause, on_quit, on_mode_change, on_show,
                 on_target_pause, get_name, icon_factory=NativeTray, on_target_stop=None):
        self.on_select, self.on_pause, self.on_quit = on_select, on_pause, on_quit
        self.on_mode_change, self.on_show = on_mode_change, on_show
        self.on_target_pause, self.get_name = on_target_pause, get_name
        self.on_target_stop = on_target_stop
        self.icon_factory = icon_factory
        self.icon = None
        self.games = {}
        self.states = {}
        self.paused = False

    def _common(self, paused):
        return (
            MenuItem("打开游戏库", self.on_show, default=True),
            MenuItem("添加游戏…", self.on_select),
            None,
            MenuItem("继续全部" if paused else "暂停全部", self.on_pause),
            MenuItem("退出全部控制器", self.on_quit),
        )

    def _library(self, paused):
        return IconSpec("Galgame BGM · 等待游戏启动", partial(self._common, paused))

    def _menu(self, exe, name, state, paused):
        toggle = None if paused else partial(self.on_target_pause, exe)
        stop = partial(self.on_target_stop, exe) if self.on_target_stop is not None else None
        rules = tuple(
            MenuItem(label, partial(self.on_mode_change, mode, exe), checked=state.mode.value == mode)
            for mode, label in MODE_LABELS.items()
        )
        return (
            MenuItem(name[:60]),
            MenuItem(state_label(state)),
            MenuItem("继续此游戏" if state.paused else "暂停此游戏", toggle),
            MenuItem("停止此游戏控制（本次）", stop),
            MenuItem("静音规则", children=(*rules, MenuItem("跟随默认规则", partial(self.on_mode_change, None, exe)))),
            None,
            *self._common(paused),
        )

    def _game(self, exe, state, paused):
        # Resolve names on the caller thread. The worker builds the menu only
        # when clicked, using this snapshot even if a later sync has arrived.
        name = self.get_name(exe)
        return IconSpec(f"{name[:70]} · {state_label(state)}", partial(self._menu, exe, name, state, paused))

    def start(self):
        if self.icon is None:
            worker = self.icon_factory(self.on_show)
            worker.start(self._library(self.paused))
            self.icon = worker

    def sync(self, states, paused=False):
        self.start()
        states = {exe: state for exe, state in states.items() if state.controlled}
        games = {
            exe: self.games[exe] if self.paused == paused and self.states.get(exe) == state
            else self._game(exe, state, paused)
            for exe, state in states.items()
        }
        self.icon.sync(games or {"": self._library(paused)})
        self.games, self.states, self.paused = games, states, paused

    def stop(self):
        if self.icon is not None:
            self.icon.stop()
            self.icon = None
        self.games, self.states, self.paused = {}, {}, False
