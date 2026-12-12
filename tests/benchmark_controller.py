r"""Synthetic controller benchmark for Windows, usable against both v2.0 and v2.1.

    python tests/benchmark_controller.py --root ..\baseline
    python tests/benchmark_controller.py

Times cover one synchronous Service.tick or the worker's audio shutdown only.
The same in-memory fixtures replace process, window and session enumeration;
path counts are logical lookups, not measured syscalls (psutil may cache).
No real audio, user settings, disk journal, UI, polling delays or OS latency.
Do not extrapolate these timings to whole-process CPU or end-to-end latency.
"""
import argparse
from contextlib import ExitStack
import json
import ntpath
from pathlib import Path
from statistics import median
import sys
from tempfile import TemporaryDirectory
from time import perf_counter_ns
from types import SimpleNamespace
from unittest.mock import patch

import psutil
import win32gui
import win32process
import win32ts


TARGETS = [fr"C:\Games\Title{i}\Game{i}.exe" for i in range(31)]
CASES = ("empty", "waiting", "foreground", "switch_out", "background", "switch_back", "minimize_visible",
         "minimized", "paused", "game_exit", "pending_recovery", "exit_idle", "exit_muted")


class Volume:
    muted = False

    def GetMute(self):
        return self.muted

    def SetMute(self, value, _):
        self.muted = bool(value)


class Desktop:
    """Each synthetic HWND is also the corresponding PID."""
    def __init__(self, case):
        from core.audio import SessionBatch

        paths = [fr"C:\Apps\App{i}.exe" for i in range(300)]
        if case not in ("empty", "waiting", "exit_idle"):
            paths[0] = TARGETS[0]
        paths[1] = r"D:\Other\Game0.exe"  # Same name, never a valid target.
        self.paths = dict(enumerate(paths, 1_000_001))
        self.game = min(self.paths)
        self.front = self.game if case in ("foreground", "switch_back", "minimize_visible") else self.game + 1
        self.minimized = case == "minimized"
        self.closed = case == "game_exit"
        self.rows = [(1, pid, ntpath.basename(path), None) for pid, path in self.paths.items()]
        self.processes = [SimpleNamespace(info={"exe": self.paths[pid]}) for _, pid, _, _ in self.rows]
        self.windows = [row[1] for row in self.rows[:40]]
        sessions = []
        for i in range(12):
            # Two game sessions on the same device, plus unrelated sessions.
            pid = self.game + max(0, i - 1)
            sessions.append(SimpleNamespace(
                endpoint=f"device{i // 6}", InstanceIdentifier=f"session{i}", State=1,
                ProcessId=pid, Process=self.process(pid), SimpleAudioVolume=Volume()))
        self.batch = SessionBatch(sessions, {"device0", "device1"})
        self.after_exit = SessionBatch(sessions[2:], self.batch.endpoints)
        self.volumes = [s.SimpleAudioVolume for s in sessions]

    def reset(self):
        self.counts = dict(process_scans=0, path_reads=0, window_scans=0,
                           audio_scans=0, journal_saves=0)

    def path(self, pid):
        self.counts["path_reads"] += 1
        return self.paths[pid]

    def process(self, pid):
        return SimpleNamespace(exe=lambda: self.path(pid))

    def old_processes(self, attrs):
        assert attrs == ["exe"]
        self.counts["process_scans"] += 1
        rows = self.processes[1:] if self.closed else self.processes
        self.counts["path_reads"] += len(rows)
        return rows

    def new_processes(self):
        self.counts["process_scans"] += 1
        return self.rows[1:] if self.closed else self.rows

    def enum_windows(self, visit, arg):
        self.counts["window_scans"] += 1
        for hwnd in self.windows[1:] if self.closed else self.windows:
            visit(hwnd, arg)

    def sessions(self):
        self.counts["audio_scans"] += 1
        return self.after_exit if self.closed else self.batch

    def save(self):
        self.counts["journal_saves"] += 1

    def install(self, stack):
        from core import windows

        stack.enter_context(patch.multiple(psutil, process_iter=self.old_processes, Process=self.process))
        stack.enter_context(patch.object(win32ts, "WTSEnumerateProcesses", self.new_processes))
        stack.enter_context(patch.object(windows, "process_path", self.path, create=True))
        stack.enter_context(patch.object(windows, "_cloaked", lambda _: False))
        stack.enter_context(patch.object(win32process, "GetWindowThreadProcessId", lambda h: (1, h)))
        stack.enter_context(patch.multiple(
            win32gui, EnumWindows=self.enum_windows, GetForegroundWindow=lambda: self.front,
            IsIconic=lambda h: self.minimized and h == self.game, IsWindowVisible=lambda _: True,
            GetWindow=lambda *_: 0, GetWindowLong=lambda *_: 0, GetWindowText=lambda _: "Title",
            GetClassName=lambda _: "App"))


def measure(case, folder, samples):
    from core.audio import PycawAudio
    from core.config import Config
    from core.focus import WinFocus
    from core.service import Service
    from core.types import MuteMode

    desktop = Desktop(case)
    cfg = Config(str(folder / f"{case}.json"))
    if case not in ("empty", "pending_recovery", "exit_idle"):
        cfg.set_targets(TARGETS)
    if case in ("minimize_visible", "minimized", "paused"):
        cfg.set_mode(MuteMode.MINIMIZED_ONLY)
    audio = PycawAudio(sessions=desktop.sessions)
    audio._save = desktop.save
    service = Service(cfg, audio, WinFocus())
    if case == "paused":
        service.pause()

    def shutdown():
        audio.restore_all()
        audio.release()

    operation = shutdown if case.startswith("exit_") else service.tick
    expected_mute = case in ("switch_out", "background", "minimized")
    elapsed = []
    with ExitStack() as stack:
        desktop.install(stack)
        for iteration in range(-20, samples):
            if case in ("switch_out", "switch_back", "game_exit"):
                # Put the previous state *and* the owned handles in place.
                desktop.reset()
                front, closed = desktop.front, desktop.closed
                desktop.closed = False
                desktop.front = desktop.game if case == "switch_out" else desktop.game + 1
                service.tick()
                assert all(v.muted == (case != "switch_out") for v in desktop.volumes[:2])
                desktop.front, desktop.closed = front, closed
            elif case in ("pending_recovery", "exit_muted"):
                # Seed the previous mute outside the measured operation.
                desktop.reset()
                audio.set_bulk({TARGETS[0]: True})
                assert all(v.muted for v in desktop.volumes[:2])
                if case == "pending_recovery":
                    audio.release()  # Rebind like a restart with only the saved baseline.
            desktop.reset()
            start = perf_counter_ns()
            operation()
            duration = perf_counter_ns() - start
            assert [v.muted for v in desktop.volumes] == [expected_mute] * 2 + [False] * 10, case
            assert bool(audio._pending) == expected_mute, case
            if not case.startswith("exit_"):
                running = case not in ("empty", "waiting", "game_exit", "pending_recovery")
                assert len(service._last_states) == int(running), case
            if iteration >= 0:
                elapsed.append(duration)
                if iteration == 0:
                    counts = desktop.counts
                assert counts == desktop.counts, case
        shutdown()
    elapsed.sort()
    return dict(p50_us=round(median(elapsed) / 1000, 2),
                p95_us=round(elapsed[(95 * samples - 1) // 100] / 1000, 2), **counts)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--samples", type=int, default=301)
    args = parser.parse_args()
    if not (args.root / "core" / "service.py").is_file() or args.samples < 1:
        parser.error("Provide a valid source directory and a positive sample count")
    sys.path.insert(0, str(args.root.resolve()))
    with TemporaryDirectory() as temp:
        results = {case: measure(case, Path(temp), args.samples) for case in CASES}
    print(json.dumps({"synthetic": True, "samples": args.samples, "results": results}, indent=2))


if __name__ == "__main__":
    main()
