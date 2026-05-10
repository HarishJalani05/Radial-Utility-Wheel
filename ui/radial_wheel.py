"""Frameless, translucent, always-on-top PyQt6 radial pie menu with 60 FPS tracking."""

from __future__ import annotations

import math

from PyQt6.QtCore import QPoint, QRectF, Qt, QTimer
from PyQt6.QtGui import QColor, QCursor, QFont, QPainter, QPainterPath, QPen
from PyQt6.QtWidgets import QWidget

from config import (
    DEADZONE_MAX,
    INNER_RADIUS,
    OUTER_RADIUS,
    SLICE_ACTIVE_BG,
    SLICE_BORDER,
    SLICE_IDLE_BG,
    TEXT_ACTIVE,
    TEXT_IDLE,
    get_slices_for_files,
)
from ui.dialogs import launch_action


def _qcolor(rgba: tuple[int, int, int, int]) -> QColor:
    return QColor(rgba[0], rgba[1], rgba[2], rgba[3])


class RadialWheel(QWidget):
    """Translucent radial pie menu centered at the cursor while Shift is held."""

    def __init__(self) -> None:
        super().__init__(
            None,
            Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
            | Qt.WindowType.Tool,
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating, True)

        self._padding = 16
        self._size = (OUTER_RADIUS + self._padding) * 2
        self.setFixedSize(self._size, self._size)

        self._files: list[str] = []
        self._slices: list[str] = []
        self._active_index: int = -1
        self._center_global = QPoint(0, 0)

        self._timer = QTimer(self)
        self._timer.setInterval(16)  # ~60 FPS
        self._timer.timeout.connect(self._track_cursor)

    def summon(self, file_paths: list[str]) -> None:
        """Show the radial wheel centered at the current cursor position."""
        slices = get_slices_for_files(file_paths)
        if not slices:
            return

        self._files = list(file_paths)
        self._slices = slices
        self._active_index = -1

        pos = QCursor.pos()
        self._center_global = pos
        half = self._size // 2
        self.move(pos.x() - half, pos.y() - half)

        self.setCursor(Qt.CursorShape.CrossCursor)
        self.show()
        self.raise_()
        self._track_cursor()
        self._timer.start()

    def dismiss_and_execute(self) -> None:
        """Hide immediately, restore cursor, and run convert_files in a daemon thread."""
        self._timer.stop()
        selected_idx = self._active_index
        files = list(self._files)
        slices = list(self._slices)

        self._active_index = -1
        self._files = []
        self._slices = []
        self.unsetCursor()
        self.hide()

        if 0 <= selected_idx < len(slices) and files:
            action = slices[selected_idx]
            launch_action(files, action)

    def _track_cursor(self) -> None:
        if not self.isVisible() or not self._slices:
            return

        pos = QCursor.pos()
        dx = pos.x() - self._center_global.x()
        dy = pos.y() - self._center_global.y()
        dist = math.hypot(dx, dy)

        if dist < INNER_RADIUS or dist > DEADZONE_MAX:
            new_idx = -1
        else:
            n = len(self._slices)
            span = 360.0 / n
            start_angle = 90.0 - span / 2.0
            # Qt angles increase counter-clockwise; negate dy for screen coordinates
            angle_deg = math.degrees(math.atan2(-dy, dx)) % 360.0
            rel_angle = (angle_deg - start_angle) % 360.0
            new_idx = int(rel_angle // span) % n

        if new_idx != self._active_index:
            self._active_index = new_idx
            self.update()

    def paintEvent(self, event) -> None:  # noqa: N802
        if not self._slices:
            return

        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

        cx = self._size / 2.0
        cy = self._size / 2.0
        n = len(self._slices)
        span = 360.0 / n
        start_base = 90.0 - span / 2.0

        outer_rect = QRectF(
            cx - OUTER_RADIUS, cy - OUTER_RADIUS, OUTER_RADIUS * 2, OUTER_RADIUS * 2
        )
        inner_rect = QRectF(
            cx - INNER_RADIUS, cy - INNER_RADIUS, INNER_RADIUS * 2, INNER_RADIUS * 2
        )

        font = QFont("Segoe UI", 9, QFont.Weight.Bold)
        painter.setFont(font)

        for idx, label in enumerate(self._slices):
            a_start = start_base + idx * span
            is_active = idx == self._active_index

            path = QPainterPath()
            path.arcMoveTo(outer_rect, a_start)
            path.arcTo(outer_rect, a_start, span)
            path.arcTo(inner_rect, a_start + span, -span)
            path.closeSubpath()

            painter.setBrush(_qcolor(SLICE_ACTIVE_BG if is_active else SLICE_IDLE_BG))
            painter.setPen(QPen(_qcolor(SLICE_BORDER), 1.5))
            painter.drawPath(path)

            mid_rad = math.radians(a_start + span / 2.0)
            mid_r = (INNER_RADIUS + OUTER_RADIUS) / 2.0
            lx = cx + mid_r * math.cos(mid_rad)
            ly = cy - mid_r * math.sin(mid_rad)

            text_rect = QRectF(lx - 46, ly - 14, 92, 28)
            painter.setPen(_qcolor(TEXT_ACTIVE if is_active else TEXT_IDLE))
            painter.drawText(text_rect, Qt.AlignmentFlag.AlignCenter, label)

        painter.end()
