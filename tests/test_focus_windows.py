import pytest
import win32gui
import win32process
import win32ts

from core import windows
from core.focus import WinFocus
from core.paths import exe_key
from core.windows import AppWindow


A = exe_key(r"C:\Game\A.exe")
B = exe_key(r"C:\Game\B.exe")


def fake_snapshot(monkeypatch, paths):
    scans, probes = [], []

    def enumerate_processes():
        scans.append(True)
        return [(1, pid, path.split("\\")[-1].upper(), None) for pid, path in paths.items()]

    def resolve(pid):
        probes.append(pid)
        return paths[pid]

    monkeypatch.setattr(win32ts, "WTSEnumerateProcesses", enumerate_processes)
    monkeypatch.setattr(windows, "process_path", resolve)
    monkeypatch.setattr(win32gui, "GetForegroundWindow", lambda: 0)
    monkeypatch.setattr(windows, "list_windows", lambda **_: pytest.fail("unexpected window scan"))
    return scans, probes


def test_single_process_scan_and_multiple_windows_minimized(monkeypatch):
    scans, probes = fake_snapshot(monkeypatch, {1: A, 2: B, 3: A, 4: r"C:\other.exe"})
    monkeypatch.setattr(win32gui, "GetForegroundWindow", lambda: 20)
    monkeypatch.setattr(win32process, "GetWindowThreadProcessId", lambda _: (1, 2))
    monkeypatch.setattr(win32gui, "IsIconic", lambda _: False)
    dialog = AppWindow(11, 3, A, "A dialog", False)

    def list_windows(*, target_pids, read_titles):
        assert target_pids == {1, 3} and not read_titles
        return [AppWindow(10, 1, A, "A", True), dialog]

    monkeypatch.setattr(windows, "list_windows", list_windows)
    focus = WinFocus()
    snap = focus.snapshot([A, B, "missing.exe"], minimized_targets={A})
    assert len(scans) == 1
    assert probes == [1, 2, 3]
    assert len(snap.targets) == 2
    assert not snap.targets[0].minimized
    assert snap.targets[1].is_foreground
    dialog = AppWindow(11, 3, A, "A dialog", True)
    assert focus.snapshot([A, B], minimized_targets={A}).targets[0].minimized


def test_empty_and_absent_targets_skip_work(monkeypatch):
    scans, probes = fake_snapshot(monkeypatch, {1: B})
    monkeypatch.setattr(win32gui, "GetForegroundWindow", lambda: pytest.fail("no running games"))
    assert WinFocus().snapshot([]).targets == []
    assert not scans
    assert WinFocus().snapshot([A]).targets == []
    assert len(scans) == 1 and not probes


def test_exact_path_is_revalidated_on_pid_reuse(monkeypatch):
    paths = {1: A, 2: B}
    _, probes = fake_snapshot(monkeypatch, paths)
    focus = WinFocus()
    assert focus.snapshot([A], minimized_targets=set()).targets[0].exe == A
    paths[1] = r"D:\Game\a.exe"
    assert not focus.snapshot([A]).targets
    assert probes == [1, 1]


@pytest.mark.parametrize("hwnd,pid", [(0, None), (123, -1), (123, 0), (123, None)])
def test_missing_foreground_or_invalid_pid_preserves_other_targets(monkeypatch, hwnd, pid):
    _, probes = fake_snapshot(monkeypatch, {-1: A, 0: A, 1: A})
    monkeypatch.setattr(win32gui, "GetForegroundWindow", lambda: hwnd)
    monkeypatch.setattr(win32gui, "IsIconic", lambda _: False)

    def resolve_window(h):
        assert h
        if pid is None:
            raise ValueError("window disappeared")
        return 0, pid

    monkeypatch.setattr(win32process, "GetWindowThreadProcessId", resolve_window)
    snap = WinFocus().snapshot([A], minimized_targets=set())
    assert probes == [1]
    assert snap.targets[0].exe == A and not snap.targets[0].is_foreground


def test_wts_failure_uses_fresh_pids_and_windowless_game_is_not_minimized(monkeypatch):
    _, probes = fake_snapshot(monkeypatch, {1: A, 2: B})

    def unavailable():
        raise OSError("WTS unavailable")

    monkeypatch.setattr(win32ts, "WTSEnumerateProcesses", unavailable)
    monkeypatch.setattr(win32process, "EnumProcesses", lambda: (0, 1, 2))
    monkeypatch.setattr(windows, "list_windows", lambda **_: [])
    snap = WinFocus().snapshot([A])
    assert probes == [1, 2]
    assert len(snap.targets) == 1 and not snap.targets[0].minimized
