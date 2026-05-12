"""Windows 11 system tray icon with Pause/Resume toggle and Quit action."""

from __future__ import annotations

import threading
from typing import Callable

from PIL import Image, ImageDraw
import pystray

from config import TRAY_COLOR


def _create_tray_icon(paused: bool = False) -> Image.Image:
    """Render a crisp circular tray icon using Pillow ImageDraw."""
    size = 64
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    fill_color = (140, 140, 150, 255) if paused else TRAY_COLOR
    draw.ellipse((6, 6, size - 6, size - 6), fill=fill_color)
    draw.ellipse((24, 24, size - 24, size - 24), fill=(28, 28, 34, 255))
    return img


class SystemTray:
    """Manages the pystray system tray icon, Pause/Resume toggle, and Quit."""

    def __init__(self, hook_manager, on_quit: Callable[[], None]) -> None:
        self._hook_manager = hook_manager
        self._on_quit = on_quit
        self._icon: pystray.Icon | None = None

    def start(self) -> None:
        if self._icon is not None:
            return

        menu = pystray.Menu(
            pystray.MenuItem(
                lambda item: "Pause" if self._hook_manager.enabled else "Resume",
                self._toggle_pause,
            ),
            pystray.Menu.SEPARATOR,
            pystray.MenuItem("Quit", self._quit),
        )

        self._icon = pystray.Icon(
            "RadialConverter",
            _create_tray_icon(paused=not self._hook_manager.enabled),
            "Radial Converter",
            menu,
        )

        threading.Thread(target=self._icon.run, daemon=True).start()

    def stop(self) -> None:
        if self._icon is not None:
            try:
                self._icon.stop()
            except Exception:
                pass
            self._icon = None

    def _toggle_pause(self, icon: pystray.Icon, item: pystray.MenuItem) -> None:
        self._hook_manager.enabled = not self._hook_manager.enabled
        paused = not self._hook_manager.enabled
        icon.icon = _create_tray_icon(paused=paused)
        icon.title = "Radial Converter (Paused)" if paused else "Radial Converter"
        icon.update_menu()

    def _quit(self, icon: pystray.Icon, item: pystray.MenuItem) -> None:
        self._hook_manager.stop()
        self.stop()
        self._on_quit()
