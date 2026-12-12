"""Cached executable icons with deterministic GDI handle cleanup."""
import ctypes
from ctypes import wintypes
from functools import lru_cache
import os
import struct

from PIL import Image, ImageDraw


# A 32-bit top-down DIB avoids loading MFC (win32ui), acquiring a screen
# DC or depending on the desktop's current pixel format.
_gdi = ctypes.WinDLL("gdi32")
_gdi.CreateDIBSection.restype = wintypes.HBITMAP
_gdi.CreateDIBSection.argtypes = (
    wintypes.HDC, ctypes.c_void_p, wintypes.UINT, ctypes.POINTER(ctypes.c_void_p),
    wintypes.HANDLE, wintypes.DWORD)


def placeholder(size=64):
    image = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    draw.rounded_rectangle((4, 4, size - 4, size - 4), radius=12, fill="#4568df")
    draw.ellipse((size * .25, size * .55, size * .48, size * .77), fill="white")
    draw.line((size * .47, size * .66, size * .47, size * .25, size * .73, size * .20),
              fill="white", width=max(2, size // 14))
    return image


@lru_cache(maxsize=256)
def get_exe_icon_pil(exe_path, large=True):
    size = 64 if large else 32
    if not exe_path or not os.path.exists(exe_path):
        return placeholder(size)
    import win32con
    import win32gui

    icon = ctypes.c_void_p()
    dc = bitmap = old = None
    try:
        result = ctypes.windll.shell32.SHDefExtractIconW(
            ctypes.c_wchar_p(exe_path), 0, 0, ctypes.byref(icon), None, size)
        if result != 0 or not icon.value:
            return placeholder(size)
        dc = win32gui.CreateCompatibleDC(0)
        # BITMAPINFOHEADER: negative height means row 0 is the top row.
        header = struct.pack("<IiiHHIIiiII", 40, size, -size, 1, 32, win32con.BI_RGB, 0, 0, 0, 0, 0)
        pixels = ctypes.c_void_p()
        bitmap = _gdi.CreateDIBSection(dc, header, win32con.DIB_RGB_COLORS, ctypes.byref(pixels), None, 0)
        if not bitmap or not pixels:
            return placeholder(size)
        old = win32gui.SelectObject(dc, bitmap)

        def draw(flags, background):
            length = size * size * 4
            ctypes.memset(pixels, background, length)
            win32gui.DrawIconEx(dc, 0, 0, icon.value, size, size, 0, None, flags)
            _gdi.GdiFlush()  # Complete queued drawing before reading DIB memory.
            return ctypes.string_at(pixels, length)

        image = Image.frombytes("RGBA", (size, size), draw(win32con.DI_NORMAL, 0), "raw", "BGRA")
        if not image.getchannel("A").getextrema()[1]:
            # Older icons use an AND mask instead of an alpha channel.
            mask = Image.frombytes("RGB", (size, size), draw(win32con.DI_MASK, 255), "raw", "BGRX").convert("L")
            image.putalpha(mask.point(lambda x: 255 - x))
        return image
    except Exception:
        return placeholder(size)
    finally:
        if old:
            win32gui.SelectObject(dc, old)
        if bitmap:
            win32gui.DeleteObject(bitmap)
        if dc:
            win32gui.DeleteDC(dc)
        if icon.value:
            win32gui.DestroyIcon(icon.value)
