"""All-render-device audio control with exact-path identity and a recovery journal."""
import ctypes
from dataclasses import dataclass, field
from functools import cache
import json
import logging
import os
from pathlib import Path
import tempfile

from .paths import exe_key

log = logging.getLogger(__name__)


@dataclass
class SessionBatch:
    sessions: list
    endpoints: set = field(default_factory=set)
    errors: list = field(default_factory=list)


@cache
def _task_mem_free():
    free = ctypes.WinDLL("ole32").CoTaskMemFree
    free.argtypes = [ctypes.c_void_p]
    free.restype = None
    return free


def _read_id(raw_method):
    # The pinned pycaw/comtypes LPWSTR wrappers convert these two out params
    # to str, losing the caller-owned allocation. Get the raw pointer instead.
    free = _task_mem_free()
    value = ctypes.c_wchar_p()
    try:
        raw_method(ctypes.byref(value))
        result = value.value
        if not result:
            raise ValueError("Missing Core Audio identifier")
        return result
    finally:
        free(value)


class DeviceSession:
    def __init__(self, endpoint, session):
        self.endpoint = endpoint
        self.session = session

    def __getattr__(self, name):
        return getattr(self.session, name)

    @property
    def InstanceIdentifier(self):
        return _read_id(self.session._ctl._IAudioSessionControl2__com_GetSessionInstanceIdentifier)


def scan_sessions():
    """Rescan active output devices when muting or restoring sessions.

    Polling also covers default-device switches, unplug/replug and audio-service
    restarts without retaining an invalid device enumerator.
    """
    import comtypes
    from pycaw.pycaw import AudioUtilities
    from pycaw.api.audiopolicy import IAudioSessionManager2, IAudioSessionControl2
    from pycaw.constants import EDataFlow, DEVICE_STATE
    from pycaw.utils import AudioSession

    enumerator = AudioUtilities.GetDeviceEnumerator()
    collection = enumerator.EnumAudioEndpoints(EDataFlow.eRender.value, DEVICE_STATE.ACTIVE.value)
    result = SessionBatch([])
    for index in range(collection.GetCount()):
        try:
            device = collection.Item(index)
            endpoint = _read_id(device._IMMDevice__com_GetId)
            interface = device.Activate(IAudioSessionManager2._iid_, comtypes.CLSCTX_ALL, None)
            manager = interface.QueryInterface(IAudioSessionManager2)
            sessions = manager.GetSessionEnumerator()
            # Mark complete only after this endpoint was successfully enumerated.
            complete = True
            for session_index in range(sessions.GetCount()):
                try:
                    control = sessions.GetSession(session_index).QueryInterface(IAudioSessionControl2)
                    result.sessions.append(DeviceSession(endpoint, AudioSession(control)))
                except Exception as exc:
                    complete = False
                    result.errors.append(str(exc))
            if complete:
                result.endpoints.add(endpoint)
        except Exception as exc:
            result.errors.append(str(exc))
    return result


class AudioPort:
    def set_bulk(self, mutes):
        raise NotImplementedError

    def restore_all(self):
        self.set_bulk({})

    def release(self):
        pass


class DummyAudio(AudioPort):
    def __init__(self):
        self.state = {}
        self.history = []

    def set_bulk(self, mutes):
        self.state.update({key: False for key in self.state if key not in mutes})
        self.state.update(mutes)
        self.history.append(dict(mutes))


class PycawAudio(AudioPort):
    def __init__(self, sessions=None, journal_path=None):
        self._sessions = sessions or scan_sessions
        self._owned = {}
        self._pending = {}
        self._dirty = False
        self.journal_path = Path(journal_path) if journal_path else None
        if self.journal_path and self.journal_path.exists():
            self._pending = json.loads(self.journal_path.read_text(encoding="utf-8"))

    @property
    def has_pending(self):
        return bool(self._pending) or self._dirty

    @staticmethod
    def _path(session, paths):
        # Never keep a PID lookup across scans. Windows can recycle the PID.
        pid = getattr(session, "ProcessId", None)
        if pid is None:
            process = session.Process
            return exe_key(process.exe()) if process else ""
        if not pid:
            return ""
        if pid not in paths:
            from .windows import process_path
            paths[pid] = exe_key(process_path(pid))
        return paths[pid]

    def _save(self):
        if not self.journal_path:
            return
        self.journal_path.parent.mkdir(parents=True, exist_ok=True)
        fd, temporary = tempfile.mkstemp(dir=self.journal_path.parent, prefix=".bgm-audio-")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as stream:
                json.dump(self._pending, stream, ensure_ascii=False)
                stream.flush()
                os.fsync(stream.fileno())
            os.replace(temporary, self.journal_path)
        finally:
            if os.path.exists(temporary):
                os.unlink(temporary)

    def _forget(self, key):
        self._owned.pop(key, None)
        self._pending.pop(key, None)
        self._dirty = True

    def _flush(self):
        if self._dirty:
            self._save()
            self._dirty = False

    def _restore(self, key):
        session, volume = self._owned[key]
        try:
            volume.SetMute(self._pending[key]["mute"], None)
        except Exception:
            # Expired sessions no longer have audio to restore.
            if session.State != 2:
                raise
        self._forget(key)

    def set_bulk(self, mutes):
        wanted = {exe_key(exe) for exe, mute in mutes.items() if mute}
        if not wanted and not self._pending:
            self._flush()
            return
        batch = self._sessions()
        if not isinstance(batch, SessionBatch):
            batch = SessionBatch(list(batch), {"default"})
        paths, new = {}, {}
        missing = {}
        pending = {}
        for key in self._pending:
            endpoint, instance = json.loads(key)
            pending.setdefault(endpoint, {})[instance] = key
            missing[key] = endpoint
        incomplete = set()
        failures = list(batch.errors)
        for session in batch.sessions:
            endpoint = getattr(session, "endpoint", "default")
            try:
                # A restore-only pass needn't resolve unrelated processes. On
                # fresh endpoints, ignore unrelated apps before allocating IDs.
                key = instance = None
                if endpoint in pending:
                    instance = session.InstanceIdentifier
                    key = pending[endpoint].get(instance)
                    missing.pop(key, None)
                if not wanted and key is None:
                    continue
                path = self._path(session, paths)
                if key is not None:
                    # Only rebind a journal entry after verifying the exact
                    # executable. A stale/mismatched handle must never be used
                    # by restore_all, even if a device reports the same ID.
                    if path != self._pending[key]["exe"]:
                        if path:
                            self._owned.pop(key, None)
                        elif key in self._owned:
                            self._restore(key)  # Process ended. Use verified handle.
                        continue
                    self._owned[key] = (session, session.SimpleAudioVolume)
                if path not in wanted or session.State == 2:
                    if key in self._owned:
                        self._restore(key)
                    continue
                volume = session.SimpleAudioVolume
                muted = bool(volume.GetMute())
                if key is None:
                    key = json.dumps([endpoint, instance or session.InstanceIdentifier])
                    new[key] = (session, volume, {"exe": path, "mute": muted})
                elif not muted:
                    volume.SetMute(True, None)
            except Exception as exc:
                incomplete.add(endpoint)
                failures.append(str(exc))
        for key, endpoint in missing.items():
            complete = endpoint in batch.endpoints and endpoint not in incomplete
            if not complete and self._pending[key]["exe"] in wanted:
                continue  # An incomplete scan is not a reason to unmute a running game.
            # Try the verified handle even if the process exited or the device
            # went away, but never prune a crash record after a partial scan.
            if key in self._owned:
                try:
                    self._restore(key)
                except Exception as exc:
                    if complete:
                        failures.append(str(exc))
            elif complete:
                self._forget(key)
        self._commit_new(new, failures)
        if failures:
            raise RuntimeError("部分音频设备或会话暂时不可用，将自动重试：" + failures[0])

    def _commit_new(self, new, failures):
        # Persist all baselines atomically, at most once per pass. A failed
        # write leaves new sessions untouched and retries removals next pass.
        removals = self._dirty
        if new:
            self._pending.update({key: entry for key, (_, _, entry) in new.items()})
            self._dirty = True
        try:
            self._flush()
        except Exception as exc:
            for key in new:
                self._pending.pop(key)
            self._dirty = removals
            failures.append(str(exc))
            return
        for key, (session, volume, entry) in new.items():
            self._owned[key] = (session, volume)
            if not entry["mute"]:
                try:
                    volume.SetMute(True, None)
                except Exception as exc:
                    failures.append(str(exc))

    def restore_all(self):
        # Rebind pending records first, including records from a previous crash.
        try:
            self.set_bulk({})
        except Exception:
            log.exception("Some sessions could not be rebound for restoration")
        for key in list(self._owned):
            try:
                self._restore(key)
            except Exception:
                log.warning("Restoration deferred until the audio device returns", exc_info=True)
        try:
            self._flush()
        except Exception:
            log.exception("Could not remove restored records from the recovery journal")
        if self._pending:
            log.warning("%s audio baselines remain in the recovery journal", len(self._pending))

    def release(self):
        # COM references must be released on their owning worker, before CoUninitialize.
        self._owned.clear()
