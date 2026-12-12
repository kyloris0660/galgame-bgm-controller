import threading
from types import SimpleNamespace

import win32gui

from app_gui import App
from core.audio import PycawAudio, SessionBatch
from core.config import Config
from core.focus import DummyFocus
from core.instance import SingleInstance
from core.service import Service
from core.types import MuteMode


def test_cached_rules_invalidated_and_multi_add_written_once(tmp_path, monkeypatch):
    cfg = Config(str(tmp_path / "test.json"))
    writes = []
    write = cfg.write
    monkeypatch.setattr(cfg, "write", lambda data: (writes.append(data), write(data)))
    cfg.set_targets(["A.exe", "B.exe"], names={"a.exe": "Game A", "b.exe": "Game B"})
    first = cfg.rules()
    assert cfg.rules() is first
    assert len(writes) == 1 and cfg.get_name("a.exe") == "Game A"
    cfg.set_mode(MuteMode.MINIMIZED_ONLY, "a.exe")
    assert cfg.rules() is not first
    assert dict(cfg.rules())["a.exe"] == MuteMode.MINIMIZED_ONLY


def test_empty_wait_is_interruptible_and_does_not_poll(tmp_path):
    cfg = Config(str(tmp_path / "test.json"))
    focus = DummyFocus(active_exe="a.exe")
    started, active = threading.Event(), threading.Event()
    service = Service(cfg, PycawAudio(lambda: []), focus, interval=30,
                      on_state=lambda states: (active if states else started).set())
    assert service.tick() is None
    service._last_states = None
    service.start()
    try:
        assert started.wait(3)
        cfg.set_targets(["a.exe"])
        service.wake()
        assert active.wait(3)
    finally:
        service.stop(wait=3)
    assert not service.thread.is_alive()


def test_empty_library_retries_offline_restore_then_sleeps(tmp_path):
    cfg = Config(str(tmp_path / "test.json"))
    batch = SessionBatch([], set())
    audio = PycawAudio(lambda: batch)
    audio._pending['["offline", "1"]'] = {"exe": "a.exe", "mute": False}
    service = Service(cfg, audio, DummyFocus())
    assert service.tick() == service.interval
    batch.endpoints.add("offline")
    assert service.tick() is None
    assert not audio.has_pending


def test_gui_queue_and_single_instance_wakeup_during_idle(monkeypatch, tmp_path):
    monkeypatch.setattr(win32gui, "Shell_NotifyIcon", lambda *_: None)
    cfg = Config(str(tmp_path / "game.json"))
    first = SingleInstance(cfg.path)
    app = App(cfg, first)
    app.root.withdraw()
    gui_thread = threading.get_ident()
    calls, errors = [], []
    app.root.report_callback_exception = lambda typ, value, tb: errors.append(value)

    def show():
        calls.append(("show", threading.get_ident()))
        app.quit()

    def send_burst():
        for i in range(50):
            app.events.put(("call", lambda i=i: calls.append((i, threading.get_ident()))))
        second = SingleInstance(cfg.path)
        second.close()

    app.events._show = show
    t = threading.Thread(target=send_burst)
    app.root.after(20, t.start)
    app.root.after(4000, app.quit)
    try:
        app.root.mainloop()
        t.join(1)
        assert not errors, errors
        assert calls == [(i, gui_thread) for i in [*range(50), "show"]]
        assert not app.svc.thread.is_alive()
        assert not app.events._thread.is_alive()
        assert app.tray.icon is None
    finally:
        first.close()


def test_ui_status_only_updates_changed_rows():
    from core.service import GameState
    from unittest.mock import Mock
    old = GameState("a.exe", False, False, MuteMode.NOT_FOREGROUND)
    new = GameState("a.exe", True, False, MuteMode.NOT_FOREGROUND)
    fake = SimpleNamespace(_rows={"0": "a.exe", "1": "idle.exe"}, tree=Mock(),
                           _rendered={"a.exe": old}, states={"a.exe": new},
                           _update_count=Mock(), _selection_changed=Mock())
    App._refresh_states(fake)
    App._refresh_states(fake)
    fake.tree.set.assert_called_once_with("0", "status", "自动静音")
    fake.tree.delete.assert_not_called()
    fake._update_count.assert_not_called()
