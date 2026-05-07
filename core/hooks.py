import os
import time
import math
import threading
import pythoncom
import win32gui
import win32com.client
from pynput import mouse, keyboard
from PyQt6.QtCore import QObject, pyqtSignal


def get_selected_file_paths() -> list[str]:
    """Queries selected file paths directly from active File Explorer or Desktop."""
    pythoncom.CoInitialize()
    paths = []
    try:
        hwnd = win32gui.GetForegroundWindow()
        class_name = win32gui.GetClassName(hwnd)
        shell = win32com.client.Dispatch("Shell.Application")

        # Check Desktop if Desktop is focused
        if class_name in ("Progman", "WorkerW"):
            desktop_win = shell.Windows().FindWindowSW(0, 0, 8, 0, 1)
            if desktop_win and desktop_win.Document:
                for item in desktop_win.Document.SelectedItems():
                    if os.path.isfile(item.Path):
                        paths.append(item.Path)
        else:
            # Check open File Explorer windows
            for window in shell.Windows():
                try:
                    if window.HWND == hwnd and window.Document:
                        for item in window.Document.SelectedItems():
                            if os.path.isfile(item.Path):
                                paths.append(item.Path)
                        if paths:
                            break
                except Exception:
                    continue
    except Exception as e:
        print(f"[Hook Error]: {e}")
    finally:
        pythoncom.CoUninitialize()
    return paths


class InputBridge(QObject):
    summon_signal = pyqtSignal(list)
    release_signal = pyqtSignal()


class HookManager:
    def __init__(self, bridge: InputBridge):
        self.bridge = bridge
        self.enabled = True
        self.shift_down = False
        self.wheel_open = False
        self.last_pos = (0, 0)

        self.mouse_listener = mouse.Listener(on_move=self.on_move)
        self.key_listener = keyboard.Listener(on_press=self.on_press, on_release=self.on_release)

    def start(self):
        self.mouse_listener.start()
        self.key_listener.start()
        print("[Hooks] Listeners started. Select a file, hold Shift, and nudge touchpad.")

    def stop(self):
        self.mouse_listener.stop()
        self.key_listener.stop()

    def try_trigger(self):
        if not self.enabled or not self.shift_down or self.wheel_open:
            return
        self.wheel_open = True
        paths = get_selected_file_paths()
        print(f"[Trigger] Shift + Move detected | Selected files: {paths}")
        if paths:
            self.bridge.summon_signal.emit(paths)
        else:
            self.wheel_open = False

    def on_move(self, x, y):
        dist = math.hypot(x - self.last_pos[0], y - self.last_pos[1])
        self.last_pos = (x, y)
        if self.shift_down and dist >= 1:
            threading.Thread(target=self.try_trigger, daemon=True).start()

    def on_press(self, key):
        if key in (keyboard.Key.shift, keyboard.Key.shift_l, keyboard.Key.shift_r):
            self.shift_down = True

    def on_release(self, key):
        if key in (keyboard.Key.shift, keyboard.Key.shift_l, keyboard.Key.shift_r):
            self.shift_down = False
            if self.wheel_open:
                self.wheel_open = False
                self.bridge.release_signal.emit()