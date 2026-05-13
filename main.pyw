"""Windowless entry point connecting InputBridge, RadialWheel, HookManager, and SystemTray."""

from __future__ import annotations

import os
import sys

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from PyQt6.QtCore import QObject, pyqtSignal
from PyQt6.QtWidgets import QApplication

from core.hooks import HookManager, InputBridge
from ui.radial_wheel import RadialWheel
from ui.tray import SystemTray


class _LifecycleBridge(QObject):
    quit_signal = pyqtSignal()


def main() -> int:
    app = QApplication(sys.argv)
    app.setQuitOnLastWindowClosed(False)

    lifecycle = _LifecycleBridge()
    lifecycle.quit_signal.connect(app.quit)

    bridge = InputBridge()
    wheel = RadialWheel()
    hooks = HookManager(bridge)
    tray = SystemTray(hooks, on_quit=lifecycle.quit_signal.emit)

    bridge.summon_signal.connect(wheel.summon)
    bridge.release_signal.connect(wheel.dismiss_and_execute)

    hooks.start()
    tray.start()

    try:
        return app.exec()
    finally:
        hooks.stop()
        tray.stop()


if __name__ == "__main__":
    sys.exit(main())
