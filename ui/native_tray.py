"""One Win32 pump for all notification icons. No Tk calls on this thread."""
import ctypes
from dataclasses import dataclass
import logging
from pathlib import Path
import threading
from typing import Callable

import win32con as wc
import win32gui as gui

log = logging.getLogger(__name__)
_CLICK = wc.WM_APP + 1
_SYNC = wc.WM_APP + 2
_STOP = wc.WM_APP + 3
_APP_ICON = Path(__file__).resolve().parents[1] / "assets" / "app.ico"


@dataclass(frozen=True)
class MenuItem:
    text: str
    action: Callable | None = None
    checked: bool = False
    default: bool = False
    children: tuple = ()


@dataclass(frozen=True)
class IconSpec:
    title: str
    menu: Callable[[], tuple]


@dataclass
class _Icon:
    uid: int
    handle: int
    spec: IconSpec


def _load_icon(exe):
    if exe:
        icon = ctypes.c_void_p()
        result = ctypes.windll.shell32.SHDefExtractIconW(
            ctypes.c_wchar_p(exe), 0, 0, ctypes.byref(icon), None, 32)
        if result == 0 and icon.value:
            return icon.value
        if icon.value:
            gui.DestroyIcon(icon.value)
    return gui.LoadImage(0, str(_APP_ICON), wc.IMAGE_ICON, 0, 0,
                         wc.LR_LOADFROMFILE | wc.LR_DEFAULTSIZE)


def _make_menu(items, actions):
    """A popup owns all attached submenus. Keep commands local to this click."""
    menu = gui.CreatePopupMenu()
    try:
        for item in items:
            if item is None:
                gui.AppendMenu(menu, wc.MF_SEPARATOR, 0, "")
                continue
            text = item.text.replace("&", "&&")
            if item.children:
                child = _make_menu(item.children, actions)
                try:
                    gui.AppendMenu(menu, wc.MF_POPUP, child, text)
                except Exception:
                    gui.DestroyMenu(child)
                    raise
                continue
            flags = wc.MF_STRING | (wc.MF_CHECKED if item.checked else 0)
            command = 0
            if item.action is None:
                flags |= wc.MF_GRAYED
            else:
                command = len(actions) + 1
                actions[command] = item.action
            gui.AppendMenu(menu, flags, command, text)
            if item.default:
                gui.SetMenuDefaultItem(menu, command, False)
        return menu
    except Exception:
        gui.DestroyMenu(menu)
        raise


class NativeTray:
    """The GUI serializes start, sync and stop. The worker owns HWND/HICON/HMENU."""

    def __init__(self, on_show):
        self.on_show = on_show
        self.hwnd = None
        self._icons = {}
        self._next_id = 1
        self._ready = threading.Event()
        self._closing = threading.Event()
        self._error = None
        self._request = None
        self._tracking = False
        self.thread = threading.Thread(target=self._run, name="BGM-Tray", daemon=True)

    def start(self, initial):
        self._initial = initial
        self.thread.start()
        if not self._ready.wait(8):
            self.stop()
            raise RuntimeError("等待 Windows 通知区域响应超时")
        if self._error:
            self.thread.join()
            raise RuntimeError(f"无法建立 Windows 托盘图标：{self._error}") from self._error

    def sync(self, specs):
        if not self.thread.is_alive() or not self.hwnd:
            raise RuntimeError("托盘线程已停止")
        # The popup menu also dispatches window messages. The GUI can update
        # other icons while a menu is open without touching native handles.
        errors = []
        self._request = (specs, errors)
        try:
            ok, handled = gui.SendMessageTimeout(self.hwnd, _SYNC, 0, 0,
                                                 wc.SMTO_ABORTIFHUNG | wc.SMTO_BLOCK, 5000)
            if not ok or not handled:
                raise RuntimeError("托盘更新超时")
        finally:
            self._request = None
        if errors:
            raise RuntimeError(f"托盘更新失败：{errors[0]}") from errors[0]

    def stop(self):
        self._closing.set()
        if self.thread.is_alive():
            if self.hwnd:
                gui.PostMessage(self.hwnd, wc.WM_CANCELMODE, 0, 0)
                gui.PostMessage(self.hwnd, _STOP, 0, 0)
            self.thread.join(5)
            if self.thread.is_alive():
                raise RuntimeError("托盘线程未能及时退出")

    def _run(self):
        atom = None
        try:
            cls = gui.WNDCLASS()
            cls.hInstance = gui.GetModuleHandle(None)
            cls.lpszClassName = f"GalBGMTray_{id(self)}"
            self._restart = gui.RegisterWindowMessage("TaskbarCreated")
            # This private HWND is not the application's close button. A
            # stray WM_CLOSE must not orphan the pump while Tk is hidden.
            cls.lpfnWndProc = {_CLICK: self._click, _SYNC: self._sync,
                              _STOP: self._stop, wc.WM_CLOSE: self._stop,
                              self._restart: self._recreate}
            atom = gui.RegisterClass(cls)
            # A hidden top-level window receives Explorer's TaskbarCreated
            # broadcast. A message-only window would miss it.
            self.hwnd = gui.CreateWindow(atom, "", wc.WS_POPUP, 0, 0, 0, 0,
                                         0, 0, cls.hInstance, None)
            self._apply({"": self._initial})
            if not self._closing.is_set():
                self._ready.set()  # Confirm NIM_ADD succeeded before allowing audio control.
                gui.PumpMessages()
        except Exception as exc:
            self._error = exc
            if self._ready.is_set():
                log.exception("Tray thread failed")
        finally:
            try:
                for key in list(self._icons):
                    self._remove(key)
                if self.hwnd:
                    gui.DestroyWindow(self.hwnd)
                    self.hwnd = None
                if atom:
                    gui.UnregisterClass(cls.lpszClassName, cls.hInstance)
            finally:
                self._ready.set()

    def _notify(self, action, icon):
        # Shell expects at most 127 UTF-16 code units plus the terminator.
        title = icon.spec.title.encode("utf-16-le")[:254].decode("utf-16-le", "ignore")
        flags = gui.NIF_MESSAGE | gui.NIF_ICON | gui.NIF_TIP
        data = (self.hwnd, icon.uid, flags, _CLICK, icon.handle, title)
        result = gui.Shell_NotifyIcon(action, data)
        if result is not None and not result:
            raise RuntimeError("Windows 通知区域拒绝操作")

    def _remove(self, key):
        icon = self._icons.pop(key)
        try:
            gui.Shell_NotifyIcon(gui.NIM_DELETE, (self.hwnd, icon.uid))
        except (gui.error, OSError):
            log.debug("Tray icon already gone", exc_info=True)
        finally:
            gui.DestroyIcon(icon.handle)

    def _apply(self, specs):
        # Always add replacements first, keeping a working management icon
        # reachable when a new game icon fails to register.
        for key, spec in specs.items():
            if key not in self._icons:
                icon = _Icon(self._next_id, _load_icon(key), spec)
                self._next_id += 1
                try:
                    self._notify(gui.NIM_ADD, icon)
                except Exception:
                    gui.DestroyIcon(icon.handle)
                    raise
                self._icons[key] = icon
            else:
                icon = self._icons[key]
                if icon.spec.title != spec.title:
                    updated = _Icon(icon.uid, icon.handle, spec)
                    try:
                        self._notify(gui.NIM_MODIFY, updated)
                    except (gui.error, OSError, RuntimeError):
                        self._notify(gui.NIM_ADD, updated)
                icon.spec = spec
        for key in self._icons.keys() - specs.keys():
            self._remove(key)

    def _sync(self, *_):
        request, self._request = self._request, None
        if request:
            specs, errors = request
            try:
                self._apply(specs)
            except Exception as exc:
                errors.append(exc)
            return 1
        return 0

    def _stop(self, *_):
        if self._closing.is_set():
            if self._tracking:
                ctypes.windll.user32.EndMenu()
            gui.PostQuitMessage(0)
        return 0

    def _recreate(self, *_):
        for icon in self._icons.values():
            try:
                self._notify(gui.NIM_ADD, icon)
            except Exception:
                log.warning("Unable to restore a tray icon after Explorer restart", exc_info=True)
        return 0

    def _click(self, hwnd, msg, uid, event):
        icon = next((i for i in self._icons.values() if i.uid == uid), None)
        if not icon or self._closing.is_set():
            return 0
        try:
            if event == wc.WM_LBUTTONUP:
                self.on_show()
            elif event == wc.WM_RBUTTONUP and not self._tracking:
                self._popup(icon)
        except Exception:
            log.exception("Tray action failed")
        return 0

    def _popup(self, icon):
        actions = {}
        menu = _make_menu(icon.spec.menu(), actions)
        try:
            x, y = gui.GetCursorPos()
            try:
                gui.SetForegroundWindow(self.hwnd)
            except gui.error:
                # Foreground focus can be locked by another application.
                log.debug("Unable to acquire foreground for tray menu", exc_info=True)
            flags = wc.TPM_RIGHTALIGN | wc.TPM_BOTTOMALIGN | wc.TPM_RETURNCMD | wc.TPM_NONOTIFY
            self._tracking = True
            command = gui.TrackPopupMenu(menu, flags, x, y, 0, self.hwnd, None)
            gui.PostMessage(self.hwnd, wc.WM_NULL, 0, 0)
        finally:
            self._tracking = False
            gui.DestroyMenu(menu)
        if command in actions and not self._closing.is_set() and icon in self._icons.values():
            actions[command]()
