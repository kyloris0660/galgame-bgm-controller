"""Exercise the pinned pycaw/comtypes ABI without opening an audio device."""
import ctypes

import comtypes
from pycaw.api.audiopolicy import IAudioSessionControl2
from pycaw.api.mmdeviceapi import IMMDevice
from pycaw.utils import AudioSession

from core import audio


def test_com_id_allocations_are_released_exactly_once(monkeypatch):
    allocate = ctypes.WinDLL("ole32").CoTaskMemAlloc
    allocate.argtypes = [ctypes.c_size_t]
    allocate.restype = ctypes.c_void_p
    free = audio._task_mem_free()
    allocated, released = [], []

    def return_string(value, out):
        text = ctypes.create_unicode_buffer(value)
        ptr = allocate(ctypes.sizeof(text))
        allocated.append(ptr)
        ctypes.memmove(ptr, text, ctypes.sizeof(text))
        out[0] = ctypes.cast(ptr, ctypes.c_wchar_p)
        return 0

    class Device(comtypes.COMObject):
        _com_interfaces_ = [IMMDevice]

        def GetId(self, this, out):
            return return_string("扬声器", out)

    class Session(comtypes.COMObject):
        _com_interfaces_ = [IAudioSessionControl2]

        def GetSessionInstanceIdentifier(self, this, out):
            return return_string("Session #1", out)

    def release(value):
        released.append(ctypes.cast(value, ctypes.c_void_p).value)
        assert released == allocated
        free(value)

    monkeypatch.setattr(audio, "_task_mem_free", lambda: release)
    device = Device().QueryInterface(IMMDevice)
    endpoint = audio._read_id(device._IMMDevice__com_GetId)
    assert endpoint == "扬声器"
    control = Session().QueryInterface(IAudioSessionControl2)
    session = audio.DeviceSession(endpoint, AudioSession(control))
    assert session.InstanceIdentifier == "Session #1"
    assert len(released) == 2
