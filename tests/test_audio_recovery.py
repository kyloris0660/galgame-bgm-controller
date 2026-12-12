import json
from types import SimpleNamespace
import pytest

from core.audio import PycawAudio, SessionBatch


class Volume:
    def __init__(self, muted=False):
        self.muted = muted
        self.writes = []
        self.offline = False

    def GetMute(self):
        return self.muted

    def SetMute(self, value, _):
        if self.offline:
            raise OSError("device invalidated")
        self.muted = bool(value)
        self.writes.append(bool(value))


def session(path, identity="s1", endpoint="speaker", muted=False):
    volume = Volume(muted)
    return SimpleNamespace(Process=SimpleNamespace(exe=lambda: path),
                           InstanceIdentifier=identity, endpoint=endpoint,
                           SimpleAudioVolume=volume, State=1)


def test_exact_path_only_and_original_mute_preserved():
    target = session(r"C:\game\Game.exe")
    other = session(r"D:\different\Game.exe", "other")
    already_muted = session(r"C:\game\Game.exe", "muted", muted=True)
    audio = PycawAudio(lambda: [target, other, already_muted])
    audio.set_bulk({r"c:/game/GAME.exe": True})
    assert target.SimpleAudioVolume.muted
    assert not other.SimpleAudioVolume.muted
    audio.set_bulk({})
    assert not target.SimpleAudioVolume.muted
    assert already_muted.SimpleAudioVolume.muted


def test_late_session_and_device_change():
    speaker = session("a.exe", "a", "speaker")
    sessions = [speaker]
    audio = PycawAudio(lambda: SessionBatch(sessions, {s.endpoint for s in sessions}))
    audio.set_bulk({"a.exe": True})
    headphones = session("a.exe", "a", "headphones")
    unrelated = session("other.exe", "unrelated", "headphones")
    sessions.extend([headphones, unrelated])
    audio.set_bulk({"a.exe": True})
    assert speaker.SimpleAudioVolume.muted and headphones.SimpleAudioVolume.muted
    assert not unrelated.SimpleAudioVolume.muted
    audio.restore_all()
    assert not headphones.SimpleAudioVolume.muted
    assert not speaker.SimpleAudioVolume.muted


def test_disconnect_pause_reconnect_restores_baseline(tmp_path):
    journal = tmp_path / "recovery.json"
    target = session("a.exe")
    batch = SessionBatch([target], {"speaker"})
    audio = PycawAudio(lambda: batch, journal)
    audio.set_bulk({"a.exe": True})
    target.SimpleAudioVolume.offline = True
    batch.sessions = []
    batch.endpoints = set()
    audio.set_bulk({})
    assert json.loads(journal.read_text())
    target.SimpleAudioVolume.offline = False
    batch.sessions = [target]
    batch.endpoints = {"speaker"}
    audio.set_bulk({})
    assert not target.SimpleAudioVolume.muted
    assert json.loads(journal.read_text()) == {}


def test_crash_recovery_uses_original_baseline(tmp_path):
    journal = tmp_path / "recovery.json"
    target = session("a.exe")
    batch = lambda: SessionBatch([target], {"speaker"})
    before_crash = PycawAudio(batch, journal)
    before_crash.set_bulk({"a.exe": True})
    restarted = PycawAudio(batch, journal)
    restarted.set_bulk({"a.exe": True})
    assert target.SimpleAudioVolume.muted
    restarted.restore_all()
    assert not target.SimpleAudioVolume.muted
    assert not json.loads(journal.read_text())


def test_partial_device_failure_keeps_working_device_controlled():
    target = session("b.exe")
    audio = PycawAudio(lambda: SessionBatch([target], {"speaker"}, ["headphone unavailable"]))
    with pytest.raises(RuntimeError, match="headphone unavailable"):
        audio.set_bulk({"b.exe": True})
    assert target.SimpleAudioVolume.muted


def test_failed_journal_write_does_not_mute(tmp_path, monkeypatch):
    target = session("a.exe")
    audio = PycawAudio(lambda: [target], tmp_path / "recovery.json")
    def fail():
        raise OSError("disk full")
    monkeypatch.setattr(audio, "_save", fail)
    with pytest.raises(RuntimeError, match="disk full"):
        audio.set_bulk({"a.exe": True})
    assert not target.SimpleAudioVolume.muted


def test_expired_session_does_not_block_exit():
    target = session("a.exe")
    audio = PycawAudio(lambda: [target])
    audio.set_bulk({"a.exe": True})
    target.State = 2
    target.SimpleAudioVolume.offline = True
    audio.restore_all()
    assert not audio._pending


def test_disconnected_device_exit_retains_recovery_record(tmp_path):
    target = session("a.exe")
    batch = SessionBatch([target], {"speaker"})
    journal = tmp_path / "recovery.json"
    audio = PycawAudio(lambda: batch, journal)
    audio.set_bulk({"a.exe": True})
    target.SimpleAudioVolume.offline = True
    batch.sessions, batch.endpoints = [], set()
    audio.restore_all()
    assert json.loads(journal.read_text())
    audio.release()
    assert not audio._owned


def test_session_disappears_before_enumeration_restores_old_handle():
    target = session("a.exe")
    batch = SessionBatch([target], {"speaker"})
    audio = PycawAudio(lambda: batch)
    audio.set_bulk({"a.exe": True})
    batch.sessions = []
    audio.set_bulk({})
    assert not target.SimpleAudioVolume.muted
    assert not audio._pending


def test_idle_foreground_and_clean_exit_never_scan(tmp_path):
    def unexpected_scan():
        pytest.fail("No session discovery needed")

    journal = tmp_path / "audio.json"
    audio = PycawAudio(unexpected_scan, journal)
    audio.set_bulk({})
    audio.set_bulk({"a.exe": False})
    audio.restore_all()
    assert not audio.has_pending and not journal.exists()


def test_empty_library_recovers_old_session_then_stops_scanning(tmp_path):
    target = session("a.exe")
    scans = []
    journal = tmp_path / "audio.json"

    def scan():
        scans.append(True)
        return SessionBatch([target], {"speaker"})

    PycawAudio(scan, journal).set_bulk({"a.exe": True})
    restarted = PycawAudio(scan, journal)
    assert restarted.has_pending
    restarted.set_bulk({})
    restarted.set_bulk({})
    restarted.restore_all()
    assert not restarted.has_pending
    assert target.SimpleAudioVolume.writes == [True, False]
    assert len(scans) == 2


def test_pid_lookup_shared_only_within_one_scan(monkeypatch):
    from core import windows
    paths = {123: r"C:\game\Game.exe"}
    calls = []

    def resolve(pid):
        calls.append(pid)
        return paths[pid]

    monkeypatch.setattr(windows, "process_path", resolve)
    targets = [session("", str(i)) for i in range(3)]
    for item in targets:
        item.ProcessId = 123
    audio = PycawAudio(lambda: targets)
    audio.set_bulk({r"c:\game\game.exe": True})
    assert calls == [123]
    assert all(item.SimpleAudioVolume.muted for item in targets)
    paths[123] = r"D:\other\Game.exe"
    other = session("", "new")
    other.ProcessId = 123
    targets[:] = [other]
    audio.set_bulk({r"c:\game\game.exe": True})
    assert calls == [123, 123]
    assert not other.SimpleAudioVolume.writes


def test_journal_writes_once_per_transition_before_muting(tmp_path, monkeypatch):
    targets = [session("a.exe", "first"), session("a.exe", "second")]
    journal = tmp_path / "audio.json"
    audio = PycawAudio(lambda: targets, journal)
    save = audio._save
    snapshots = []

    def record():
        save()
        snapshots.append((json.loads(journal.read_text()),
                          [item.SimpleAudioVolume.muted for item in targets]))

    monkeypatch.setattr(audio, "_save", record)
    audio.set_bulk({"a.exe": True})
    audio.set_bulk({"a.exe": True})
    assert len(snapshots) == 1 and len(snapshots[0][0]) == 2
    assert snapshots[0][1] == [False, False]
    assert all(item.SimpleAudioVolume.writes == [True] for item in targets)
    audio.set_bulk({})
    assert len(snapshots) == 2 and snapshots[1] == ({}, [False, False])


def test_failed_removal_retries_journal_without_muting_again(tmp_path, monkeypatch):
    target = session("a.exe")
    audio = PycawAudio(lambda: [target], tmp_path / "audio.json")
    audio.set_bulk({"a.exe": True})
    with monkeypatch.context() as patch:
        def fail():
            raise OSError("disk full")

        patch.setattr(audio, "_save", fail)
        with pytest.raises(RuntimeError, match="disk full"):
            audio.set_bulk({})
    assert audio.has_pending
    audio.set_bulk({})
    assert not audio.has_pending and not json.loads(audio.journal_path.read_text())
    assert target.SimpleAudioVolume.writes == [True, False]


def test_reused_session_id_never_restores_different_executable(tmp_path):
    original = session(r"C:\game\a.exe")
    impostor = session(r"D:\other\a.exe", muted=True)
    batch = SessionBatch([original], {"speaker"})
    journal = tmp_path / "audio.json"
    PycawAudio(lambda: batch, journal).set_bulk({r"C:\game\a.exe": True})
    batch.sessions = [impostor]
    restarted = PycawAudio(lambda: batch, journal)
    restarted.restore_all()
    assert not impostor.SimpleAudioVolume.writes and restarted.has_pending
    batch.sessions = [original]
    restarted.set_bulk({})
    assert not original.SimpleAudioVolume.muted
    assert not restarted.has_pending


def test_failed_session_id_read_keeps_other_sessions_and_crash_record(tmp_path):
    class Broken:
        endpoint = "speaker"

        @property
        def InstanceIdentifier(self):
            raise OSError("invalid session")

    target = session("a.exe")
    other = session("b.exe", "other")
    batch = SessionBatch([target], {"speaker"})
    journal = tmp_path / "audio.json"
    PycawAudio(lambda: batch, journal).set_bulk({"a.exe": True})
    restarted = PycawAudio(lambda: batch, journal)
    batch.sessions = [Broken(), other]
    with pytest.raises(RuntimeError, match="invalid session"):
        restarted.set_bulk({"b.exe": True})
    assert other.SimpleAudioVolume.muted and len(json.loads(journal.read_text())) == 2
    batch.sessions = [target, other]
    restarted.set_bulk({})
    assert not target.SimpleAudioVolume.muted and not other.SimpleAudioVolume.muted
