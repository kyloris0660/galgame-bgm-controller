from pathlib import Path

import pytest
import win32gui

from core.icons import get_exe_icon_pil, placeholder


APP_ICON = str(Path(__file__).resolve().parents[1] / "assets" / "app.ico")


@pytest.mark.parametrize("large, size", [(True, 64), (False, 32)])
def test_icon_extraction_uses_real_pixels_and_keeps_alpha(large, size):
    image = get_exe_icon_pil(APP_ICON, large)
    assert image.mode == "RGBA" and image.size == (size, size)
    assert image.getchannel("A").getextrema()[1] > 0
    assert image.tobytes() != placeholder(size).tobytes()
    assert get_exe_icon_pil(APP_ICON, large) is image


def test_draw_failure_releases_native_objects_and_falls_back(monkeypatch):
    released = []

    def track(name):
        original = getattr(win32gui, name)

        def release(handle):
            result = original(handle)
            released.append(name)
            return result

        monkeypatch.setattr(win32gui, name, release)

    for name in ("DeleteObject", "DeleteDC", "DestroyIcon"):
        track(name)

    def fail(*args):
        raise OSError("Simulated icon rendering failure")

    monkeypatch.setattr(win32gui, "DrawIconEx", fail)
    image = get_exe_icon_pil.__wrapped__(APP_ICON)
    assert image.tobytes() == placeholder().tobytes()
    assert released == ["DeleteObject", "DeleteDC", "DestroyIcon"]
