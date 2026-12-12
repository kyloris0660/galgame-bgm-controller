import argparse
import threading
from pathlib import Path

import win32api
import win32con

from core.config import Config, DEFAULT_PATH
from core.audio import PycawAudio
from core.focus import WinFocus
from core.instance import SingleInstance
from core.service import Service


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--config", default=DEFAULT_PATH)
    parser.add_argument("--smoke-test", type=float, metavar="SECONDS",
                        help="Exit normally after the indicated test duration")
    args = parser.parse_args()
    instance = SingleInstance(args.config)
    if not instance.primary:
        print("A controller is already running for this configuration.")
        instance.close()
        return
    stopping = threading.Event()
    done = threading.Event()

    def console_signal(event):
        stopping.set()
        if event not in (win32con.CTRL_C_EVENT, win32con.CTRL_BREAK_EVENT):
            done.wait(4)
        return True

    try:
        service = Service(Config(args.config), PycawAudio(journal_path=Path(args.config).with_suffix(".audio-state.json")), WinFocus(),
                          on_error=lambda error: print("Audio:", error or "recovered"))
        print("BGM Controller running. Press Ctrl+C to restore audio and exit.")
        win32api.SetConsoleCtrlHandler(console_signal, True)
        service.start()
        try:
            stopping.wait(args.smoke_test)
        finally:
            service.stop()
            win32api.SetConsoleCtrlHandler(console_signal, False)
    finally:
        done.set()
        instance.close()


if __name__ == "__main__":
    main()
