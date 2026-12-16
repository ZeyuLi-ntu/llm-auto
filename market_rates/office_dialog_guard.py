"""Close the specific Office activation prompt while a workflow child runs."""
from __future__ import annotations

import ctypes
from ctypes import wintypes
from datetime import datetime
import os
from pathlib import Path
import threading
import time


class OfficeActivationGuard:
    def __init__(self, log_path):
        self.log_path = Path(log_path)
        self.stop = threading.Event()
        self.thread = None
        if os.name == 'nt':
            user32 = ctypes.WinDLL('user32', use_last_error=True)
            self.find = user32.FindWindowW
            self.find.argtypes = (wintypes.LPCWSTR, wintypes.LPCWSTR)
            self.find.restype = wintypes.HWND
            self.find_child = user32.FindWindowExW
            self.find_child.argtypes = (wintypes.HWND, wintypes.HWND, wintypes.LPCWSTR, wintypes.LPCWSTR)
            self.find_child.restype = wintypes.HWND
            self.post = user32.PostMessageW
            self.post.argtypes = (wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)
            self.post.restype = wintypes.BOOL

    def __enter__(self):
        if os.name == 'nt':
            self.thread = threading.Thread(target=self._watch, name='office-activation-guard', daemon=True)
            self.thread.start()
        return self

    def __exit__(self, exc_type, exc, tb):
        self.stop.set()
        if self.thread is not None:
            self.thread.join(timeout=2)

    def _watch(self):
        last_attempt = 0.0
        while not self.stop.is_set():
            window = self.find(None, 'Microsoft Office Activation Wizard')
            now = time.monotonic()
            if window and now - last_attempt >= 1.0:
                button = self.find_child(window, None, 'Button', 'Close')
                clicked = bool(button and self.post(button, 0x00F5, 0, 0))  # BM_CLICK
                closed = bool(self.post(window, 0x0010, 0, 0))  # WM_CLOSE
                self.log_path.parent.mkdir(parents=True, exist_ok=True)
                with self.log_path.open('a', encoding='utf8') as log:
                    log.write(f'{datetime.now().isoformat()} title=Microsoft Office Activation Wizard '
                              f'button_click={clicked} window_close={closed}\n')
                print('已发送关闭 Office 激活提示窗口的操作。', flush=True)
                last_attempt = now
            self.stop.wait(0.25)
