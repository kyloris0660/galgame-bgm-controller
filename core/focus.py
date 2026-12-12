import ntpath

from .paths import exe_key
from .types import EventSnapshot, TargetStatus


class FocusPort:
    def snapshot(self, targets_lower, *, minimized_targets=None):
        raise NotImplementedError


class DummyFocus(FocusPort):
    def __init__(self, active_exe=None, minimized=None, running=None):
        self.active_exe = active_exe
        self.minimized = minimized or set()
        self.running = running

    def snapshot(self, targets_lower, *, minimized_targets=None):
        minimized = self.minimized if minimized_targets is None else self.minimized & minimized_targets
        return EventSnapshot(self.active_exe, [
            TargetStatus(t, self.active_exe == t, t in minimized)
            for t in targets_lower if self.running is None or t in self.running])


def _candidate_pids(names):
    """Ask Windows for PID/name pairs in bulk. Names are only a prefilter."""
    import pywintypes
    import win32process
    import win32ts

    try:
        rows = win32ts.WTSEnumerateProcesses()
    except (OSError, pywintypes.error):
        rows = None
    if not rows:
        # WTS can be unavailable on a restricted desktop. Fail over to a
        # fresh PID list, never to previously cached Process.exe() values.
        return win32process.EnumProcesses()
    return (pid for _, pid, name, _ in rows
            if not name or ntpath.normcase(name).rsplit("\\", 1)[-1] in names)


def _running_processes(wanted):
    from .windows import process_path

    names = {ntpath.basename(path) for path in wanted}
    running = {}
    for pid in _candidate_pids(names):
        if not pid or pid < 0:
            continue
        key = exe_key(process_path(pid))
        if key and key in wanted:
            running[pid] = key
    return running


class WinFocus(FocusPort):
    def snapshot(self, targets_lower, *, minimized_targets=None):
        """Only inspect taskbar windows when a running game's rule needs it."""
        if not targets_lower:
            return EventSnapshot(None, [])
        processes = _running_processes(set(targets_lower))
        if not processes:
            return EventSnapshot(None, [])

        import win32gui
        import win32process
        from .windows import list_windows

        running = set(processes.values())
        active = None
        try:
            hwnd = win32gui.GetForegroundWindow()
            if hwnd and not win32gui.IsIconic(hwnd):
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                active = processes.get(pid)
        except (OSError, ValueError, win32gui.error):
            pass
        minimized = {}
        pids = {pid for pid, path in processes.items()
                if minimized_targets is None or path in minimized_targets}
        if pids:
            for window in list_windows(target_pids=pids, read_titles=False):
                path = exe_key(window.exe)
                if processes.get(window.pid) == path:
                    minimized[path] = minimized.get(path, True) and window.minimized
        return EventSnapshot(active, [
            TargetStatus(exe, exe == active, minimized.get(exe, False))
            for exe in targets_lower if exe in running])
