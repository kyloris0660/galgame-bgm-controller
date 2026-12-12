"""Wake Tk only for queued work. Never block an audio or tray thread on Tcl."""
import logging
from queue import SimpleQueue
import threading
import tkinter as tk

import win32event


class Inbox(SimpleQueue):
    def __init__(self, root, drain, instance=None, show=None):
        super().__init__()
        self._root, self._drain = root, drain
        self._show = show
        self._wake = win32event.CreateEvent(None, False, False, None)
        self._handles = [self._wake]
        if instance is not None:
            self._handles.append(instance.event)
        self._closed = False
        self._thread = threading.Thread(target=self._wait, name="BGM-UI-Notify", daemon=True)
        root.bind("<<BGMInbox>>", self._deliver)

    def start(self):
        # Called inside mainloop. The supported Python 3.13 Windows builds
        # ship threaded Tcl, which marshals event_generate to the Tk thread.
        self._thread.start()

    def put(self, item):
        if not self._closed:
            super().put(item)
            win32event.SetEvent(self._wake)

    def _wait(self):
        while not self._closed:
            signal = win32event.WaitForMultipleObjects(self._handles, False, win32event.INFINITE)
            if self._closed:
                return
            if signal == win32event.WAIT_OBJECT_0 + 1:
                super().put(("call", self._show))
            try:
                self._root.event_generate("<<BGMInbox>>", when="tail")
            except (tk.TclError, RuntimeError):
                if not self._closed:
                    logging.getLogger(__name__).exception("Tk event delivery failed")
                return

    def _deliver(self, _event):
        try:
            if not self._closed:
                self._drain()
        finally:
            if not self._closed and not self.empty():
                win32event.SetEvent(self._wake)

    def close(self, finished):
        self._closed = True
        win32event.SetEvent(self._wake)
        # A synchronous join could deadlock a final event_generate in flight.
        # Keep processing Tcl events until the notifier has returned.
        def finish():
            if self._thread.is_alive():
                self._root.after(5, finish)
            else:
                self._root.unbind("<<BGMInbox>>")
                self._wake.Close()
                finished()
        finish()
