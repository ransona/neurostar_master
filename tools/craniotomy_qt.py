from array import array
import ctypes
import json
import math
import os
import shutil
import subprocess
import sys
import threading
import time
import traceback
from dataclasses import dataclass
from pathlib import Path

from PySide6.QtCore import (
    QByteArray,
    QBuffer,
    QEvent,
    QIODevice,
    QObject,
    QPoint,
    QPointF,
    QRectF,
    QSize,
    Qt,
    QProcess,
    QTimer,
    Signal,
    QLockFile,
    qInstallMessageHandler,
)
from PySide6.QtGui import QColor, QCursor, QDoubleValidator, QFont, QImage, QKeySequence, QPainter, QPainterPath, QPen, QPixmap
try:
    from PySide6.QtMultimedia import QAudioFormat, QAudioSink, QMediaDevices
except ImportError:  # Keep the planner usable if QtMultimedia is omitted by a custom build.
    QAudioFormat = QAudioSink = QMediaDevices = None
from PySide6.QtWidgets import (
    QApplication,
    QAbstractButton,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QInputDialog,
    QFileDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QScrollArea,
    QSpinBox,
    QProgressBar,
    QPushButton,
    QKeySequenceEdit,
    QSizePolicy,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from direct_api_controller import StereoDriveController, StereoDriveError
import pulsed_protocol
from stereodrive_api.event_log import EventLog


user32 = ctypes.WinDLL("user32", use_last_error=True) if sys.platform == "win32" else None
gdi32 = ctypes.WinDLL("gdi32", use_last_error=True) if sys.platform == "win32" else None

SRCCOPY = 0x00CC0020
BI_RGB = 0
DIB_RGB_COLORS = 0
PW_RENDERFULLCONTENT = 0x00000002


class BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [
        ("biSize", ctypes.c_uint32),
        ("biWidth", ctypes.c_int32),
        ("biHeight", ctypes.c_int32),
        ("biPlanes", ctypes.c_uint16),
        ("biBitCount", ctypes.c_uint16),
        ("biCompression", ctypes.c_uint32),
        ("biSizeImage", ctypes.c_uint32),
        ("biXPelsPerMeter", ctypes.c_int32),
        ("biYPelsPerMeter", ctypes.c_int32),
        ("biClrUsed", ctypes.c_uint32),
        ("biClrImportant", ctypes.c_uint32),
    ]


def _user_app_data_root() -> Path:
    """Stable per-user settings location, independent of the checked-out repo."""
    return Path(os.environ.get("APPDATA", str(Path.home() / "AppData" / "Roaming"))) / "Neurostar_Master"


def _copy_legacy_user_file(source: Path, destination: Path) -> None:
    """Migrate once without overwriting newer data or deleting the old copy."""
    if destination.exists() or not source.is_file():
        return
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, destination)


_QtMessageBox = QMessageBox
_active_event_log = None
_exception_hooks_installed = False
_previous_qt_message_handler = None


def _log_dialog_event(parent, event, **fields):
    logger = getattr(parent, "event_log", None)
    candidate = parent
    while logger is None and candidate is not None:
        try:
            candidate = candidate.parentWidget()
        except AttributeError:
            candidate = None
        logger = getattr(candidate, "event_log", None) if candidate is not None else None
    logger = logger or _active_event_log
    if logger is not None:
        logger.write(event, **fields)


class LoggedMessageBox(_QtMessageBox):
    """Record both the text and outcome of all standard message boxes."""

    @staticmethod
    def _run_logged_dialog(method, parent, title, text, *args, **kwargs):
        details = {"level": method, "title": str(title), "text": str(text)}
        _log_dialog_event(parent, "ui.dialog.open", **details)
        result = getattr(_QtMessageBox, method)(parent, title, text, *args, **kwargs)
        result_value = getattr(result, "value", result)
        _log_dialog_event(parent, "ui.dialog.close", **details, result=result_value)
        return result

    @staticmethod
    def information(parent, title, text, *args, **kwargs):
        return LoggedMessageBox._run_logged_dialog("information", parent, title, text, *args, **kwargs)

    @staticmethod
    def warning(parent, title, text, *args, **kwargs):
        return LoggedMessageBox._run_logged_dialog("warning", parent, title, text, *args, **kwargs)

    @staticmethod
    def critical(parent, title, text, *args, **kwargs):
        return LoggedMessageBox._run_logged_dialog("critical", parent, title, text, *args, **kwargs)

    @staticmethod
    def question(parent, title, text, *args, **kwargs):
        return LoggedMessageBox._run_logged_dialog("question", parent, title, text, *args, **kwargs)

    def exec(self, *args, **kwargs):
        details = {"title": self.windowTitle(), "text": self.text()}
        _log_dialog_event(self.parentWidget(), "ui.dialog.open", level="custom", **details)
        result = super().exec(*args, **kwargs)
        result_value = getattr(result, "value", result)
        clicked = self.clickedButton()
        _log_dialog_event(
            self.parentWidget(),
            "ui.dialog.close",
            level="custom",
            **details,
            result=result_value,
            clicked_button=clicked.text() if clicked is not None else None,
        )
        return result


QMessageBox = LoggedMessageBox


def _install_exception_event_logging():
    global _exception_hooks_installed, _previous_qt_message_handler
    if _exception_hooks_installed:
        return
    previous_sys_hook = sys.excepthook
    previous_thread_hook = threading.excepthook

    def log_uncaught_exception(exc_type, exc_value, exc_traceback):
        if _active_event_log is not None:
            _active_event_log.write(
                "python.uncaught_exception",
                exception_type=getattr(exc_type, "__name__", str(exc_type)),
                message=str(exc_value),
                traceback="".join(traceback.format_exception(exc_type, exc_value, exc_traceback)),
            )
        previous_sys_hook(exc_type, exc_value, exc_traceback)

    def log_uncaught_thread_exception(args):
        if _active_event_log is not None:
            _active_event_log.write(
                "thread.uncaught_exception",
                thread_name=args.thread.name if args.thread else None,
                exception_type=getattr(args.exc_type, "__name__", str(args.exc_type)),
                message=str(args.exc_value),
                traceback="".join(traceback.format_exception(args.exc_type, args.exc_value, args.exc_traceback)),
            )
        previous_thread_hook(args)

    def log_qt_message(message_type, context, message):
        if _active_event_log is not None:
            _active_event_log.write(
                "qt.message",
                severity=getattr(message_type, "value", message_type),
                message=str(message),
                category=getattr(context, "category", None),
                file=getattr(context, "file", None),
                line=getattr(context, "line", None),
                function=getattr(context, "function", None),
            )
        if _previous_qt_message_handler is not None:
            _previous_qt_message_handler(message_type, context, message)

    sys.excepthook = log_uncaught_exception
    threading.excepthook = log_uncaught_thread_exception
    _previous_qt_message_handler = qInstallMessageHandler(log_qt_message)
    _exception_hooks_installed = True


class BITMAPINFO(ctypes.Structure):
    _fields_ = [
        ("bmiHeader", BITMAPINFOHEADER),
        ("bmiColors", ctypes.c_uint32 * 3),
    ]


class NumericLineEdit(QLineEdit):
    valueChanged = Signal(int)

    def __init__(
        self,
        value: float | int = 0,
        minimum: float | int = -100.0,
        maximum: float | int = 100.0,
        integer: bool = False,
    ) -> None:
        super().__init__()
        self._minimum = minimum
        self._maximum = maximum
        self._integer = integer
        self.setAlignment(Qt.AlignmentFlag.AlignRight)
        self.setValue(value)
        self.editingFinished.connect(self._commit_text)

    def setRange(self, minimum: float | int, maximum: float | int) -> None:  # noqa: N802
        self._minimum = minimum
        self._maximum = maximum
        self.setValue(self.value())

    def maximum(self) -> float | int:
        return self._maximum

    def value(self) -> float | int:
        text = self.text().strip()
        try:
            value = float(text)
        except ValueError:
            value = float(self._minimum)
        value = max(float(self._minimum), min(float(self._maximum), value))
        if self._integer:
            return int(round(value))
        return value

    def setValue(self, value: float | int) -> None:  # noqa: N802
        value = max(float(self._minimum), min(float(self._maximum), float(value)))
        if self._integer:
            text = str(int(round(value)))
        else:
            text = f"{value:g}"
        changed = self.text() != text
        self.setText(text)
        if changed and not self.signalsBlocked():
            self.valueChanged.emit(int(round(value)))

    def _commit_text(self) -> None:
        self.setValue(self.value())


class PositionReadout(QLabel):
    doubleClicked = Signal()

    def mouseDoubleClickEvent(self, event) -> None:  # noqa: N802
        if event.button() == Qt.MouseButton.LeftButton:
            self.doubleClicked.emit()
            event.accept()
            return
        super().mouseDoubleClickEvent(event)


class ImpedanceReadout(QPushButton):
    singleClicked = Signal()
    doubleClicked = Signal()

    def __init__(self, parent=None):
        super().__init__("Impedance: --", parent)
        self._double_click_release = False
        self._click_timer = QTimer(self)
        self._click_timer.setSingleShot(True)
        self._click_timer.setTimerType(Qt.TimerType.PreciseTimer)
        self._click_timer.timeout.connect(self.singleClicked.emit)
        self.clicked.connect(lambda: self._click_timer.start(QApplication.doubleClickInterval()))

    def mousePressEvent(self, event) -> None:  # noqa: N802
        self._double_click_release = False
        super().mousePressEvent(event)

    def mouseDoubleClickEvent(self, event) -> None:  # noqa: N802
        if event.button() == Qt.MouseButton.LeftButton:
            self._click_timer.stop()
            self._double_click_release = True
            self.setDown(False)
            self.doubleClicked.emit()
            event.accept()
            return
        super().mouseDoubleClickEvent(event)

    def mouseReleaseEvent(self, event) -> None:  # noqa: N802
        if self._double_click_release and event.button() == Qt.MouseButton.LeftButton:
            self._double_click_release = False
            event.accept()
            return
        super().mouseReleaseEvent(event)


class ImpedancePlotWidget(QWidget):
    """Small dependency-free live plot for raw drill impedance samples."""

    WINDOW_SECONDS = 30
    MAX_IMPEDANCE = 3000

    def __init__(self, parent=None):
        super().__init__(parent)
        self.samples: list[tuple[float, int | None]] = []
        self.threshold: int | None = None
        self.setMinimumSize(620, 280)

    def add_sample(self, value: int | None) -> None:
        now = time.monotonic()
        self.samples.append((now, value))
        self.samples = [(t, sample) for t, sample in self.samples
                        if t >= now - self.WINDOW_SECONDS]
        self.update()

    def clear(self) -> None:
        self.samples.clear()
        self.update()

    def set_threshold(self, value: int | None) -> None:
        self.threshold = None if value is None or value <= 0 else int(value)
        self.update()

    def paintEvent(self, event) -> None:  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        rect = QRectF(self.rect()).adjusted(50, 16, -28, -34)
        painter.fillRect(self.rect(), QColor("#fbfdfb"))
        for value in range(0, self.MAX_IMPEDANCE + 1, 1000):
            y = rect.bottom() - rect.height() * value / self.MAX_IMPEDANCE
            painter.setPen(QPen(QColor("#dce6dd"), 1))
            painter.drawLine(QPointF(rect.left(), y), QPointF(rect.right(), y))
            painter.setPen(QColor("#526052"))
            painter.drawText(QRectF(0, y - 10, rect.left() - 8, 20),
                             Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, str(value))
        for seconds in range(-self.WINDOW_SECONDS, 1, 5):
            x = rect.right() + rect.width() * seconds / self.WINDOW_SECONDS
            painter.setPen(QPen(QColor("#dce6dd"), 1))
            painter.drawLine(QPointF(x, rect.top()), QPointF(x, rect.bottom()))
            painter.setPen(QColor("#526052"))
            painter.drawText(QRectF(x - 24, rect.bottom() + 4, 48, 20),
                             Qt.AlignmentFlag.AlignCenter, f"{seconds} s")
        painter.setPen(QPen(QColor("#b7c8b9"), 1))
        painter.drawRect(rect)

        painter.setClipRect(rect)
        if self.threshold is not None:
            threshold_y = rect.bottom() - rect.height() * self.threshold / self.MAX_IMPEDANCE
            painter.setPen(QPen(QColor("#c62828"), 2, Qt.PenStyle.DotLine))
            painter.drawLine(QPointF(rect.left(), threshold_y), QPointF(rect.right(), threshold_y))
        painter.setPen(QPen(QColor("#2563a6"), 2))
        start = time.monotonic() - self.WINDOW_SECONDS
        points: list[QPointF] = []

        def draw_segment() -> None:
            if len(points) == 1:
                painter.drawPoint(points[0])
            elif points:
                painter.drawPolyline(points)

        for timestamp, value in self.samples:
            if timestamp < start:
                continue
            if value is None:
                # A short missing sample normally means the USB gate was
                # occupied by a movement/status request. Leave the gap
                # interpolated by the line between the surrounding samples.
                continue
            x = rect.left() + rect.width() * (timestamp - start) / self.WINDOW_SECONDS
            y = rect.bottom() - rect.height() * value / self.MAX_IMPEDANCE
            points.append(QPointF(x, y))
        draw_segment()


class ImpedanceAudio(QObject):
    """Short, banded tones for valid readings in the impedance plot."""

    def __init__(self, parent):
        super().__init__(parent)
        self.enabled = False
        self.value = None
        self.sample_time = 0.0
        self.band_hz = None
        self.sink = None
        self.buffer = None
        self.timer = QTimer(self)
        self.timer.setInterval(250)
        self.timer.timeout.connect(self._play)

    @staticmethod
    def frequency_hz(value: int) -> float:
        fraction = 1 - max(0, min(ImpedancePlotWidget.MAX_IMPEDANCE, value)) / ImpedancePlotWidget.MAX_IMPEDANCE
        return 700 * 3 ** (round(fraction * 8) / 8)

    def set_enabled(self, enabled: bool) -> None:
        self.enabled = enabled
        self._update_playback()

    def set_value(self, value: int | None) -> None:
        self.value = value
        self.sample_time = time.monotonic()
        self._update_playback()

    def _update_playback(self) -> None:
        if not self.enabled or self.value is None:
            self.timer.stop()
            if self.sink is not None:
                self.sink.stop()
        elif not self.timer.isActive():
            self.timer.start()
            self._play()

    def _play(self) -> None:
        if self.value is None or time.monotonic() - self.sample_time > .35:
            self.set_value(None)
            return
        if QAudioSink is None or QMediaDevices is None:
            return
        if self.sink is None:
            device = QMediaDevices.defaultAudioOutput()
            if device.isNull():
                return
            audio_format = QAudioFormat()
            audio_format.setSampleRate(22050)
            audio_format.setChannelCount(1)
            audio_format.setSampleFormat(QAudioFormat.SampleFormat.Int16)
            self.sink = QAudioSink(device, audio_format, self)
            self.sink.setVolume(0.35)
            self.buffer = QBuffer(self)
        self.sink.stop()
        self.buffer.close()
        frequency = self.frequency_hz(self.value)
        if frequency != self.band_hz:
            count = 2205
            pcm = array("h", (
                int(5500 * min(1.0, i / 220, (count - 1 - i) / 220)
                    * math.sin(2 * math.pi * frequency * i / 22050))
                for i in range(count)
            ))
            self.buffer.setData(QByteArray(pcm.tobytes()))
            self.band_hz = frequency
        if self.buffer.open(QIODevice.OpenModeFlag.ReadOnly):
            self.sink.start(self.buffer)


# Native screenshot helpers are not used by the direct backend. Guard their
# signatures so the direct API simulator can run on non-Windows systems.
if user32 is not None:
    user32.GetDC.argtypes = [ctypes.c_void_p]
    user32.GetDC.restype = ctypes.c_void_p
    user32.ReleaseDC.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    user32.ReleaseDC.restype = ctypes.c_int
    user32.PrintWindow.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint]
    user32.PrintWindow.restype = ctypes.c_bool
    gdi32.CreateCompatibleDC.argtypes = [ctypes.c_void_p]
    gdi32.CreateCompatibleDC.restype = ctypes.c_void_p
    gdi32.DeleteDC.argtypes = [ctypes.c_void_p]
    gdi32.DeleteDC.restype = ctypes.c_bool
    gdi32.CreateCompatibleBitmap.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_int]
    gdi32.CreateCompatibleBitmap.restype = ctypes.c_void_p
    gdi32.DeleteObject.argtypes = [ctypes.c_void_p]
    gdi32.DeleteObject.restype = ctypes.c_bool
    gdi32.SelectObject.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    gdi32.SelectObject.restype = ctypes.c_void_p
    gdi32.GetDIBits.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint,
        ctypes.c_uint, ctypes.c_void_p, ctypes.POINTER(BITMAPINFO), ctypes.c_uint]
    gdi32.GetDIBits.restype = ctypes.c_int


MOVE_SPEED_OPTIONS_MM = [0.001, 0.005, 0.01, 0.02, 0.05, 0.1, 0.2, 0.5, 1.0, 2.0, 5.0]
DEFAULT_MOVE_SPEED_MM = 0.05
INJECTION_VOLUME_OPTIONS_NL = [10, 20, 50, 100, 200, 500, 1000, 2000]
DEFAULT_INJECTION_VOLUME_NL = 100
SYRINGE_MIN_NL = 500.0
SYRINGE_MAX_NL = 4500.0
# Fixed horizontal offset of the injection needle tip from the tracked drill
# reference, expressed in the planner's Bregma coordinate frame.  DV is
# intentionally omitted: needle length varies by manufactured pipette.
NEEDLE_OFFSET_AP_MM = 5.0
NEEDLE_OFFSET_ML_MM = 21.7
NOMINAL_BREGMA_LAMBDA_MM = 4.2
EXPORT_MM_DECIMALS = 3


@dataclass
class SeedPoint:
    index: int
    angle_deg: float
    ap: float
    ml: float
    dv: float | None = None
    sampled_ap: float | None = None
    sampled_ml: float | None = None


@dataclass
class InjectionSite:
    ap: float
    ml: float
    dv: float | None = None
    generated: bool = False


@dataclass
class StoredLocation:
    ap: float
    ml: float
    dv: float
    coordinate_system: str = "bregma"


@dataclass
class InjectionProtocolSettings:
    main_volume_nl: int
    insertion_rate_nl_min: float
    main_rate_nl_min: float
    injection_depth_mm: float
    insert_retract_speed_um_s: float
    overshoot_mm: float
    post_inject_pause_s: float


@dataclass
class CraniotomyConfig:
    diameter_mm: float
    seed_count: int
    trajectory_points: int
    cut_offset_dv_mm: float
    max_depth_mm: float
    depth_per_round_mm: float
    skull_thickness_mm: float
    round_time_seconds: float
    drill_rate_mm_per_s: float
    auto_start_rounds: bool
    drilling_mode: str
    hole_spacing_mm: float
    delay_at_depth_seconds: float = 3.0


class ProjectionWidget(QWidget):
    freeze_drawn = Signal(int)
    unfreeze_drawn = Signal(int)
    borehole_freeze_drawn = Signal(int)
    borehole_unfreeze_drawn = Signal(int)
    trajectory_point_selected = Signal(int)
    location_double_clicked = Signal(float, float)
    location_clicked = Signal(float, float)

    def __init__(self, x_label: str, y_label: str, invert_y: bool = False, parent: QWidget | None = None):
        super().__init__(parent)
        self.x_label = x_label
        self.y_label = y_label
        self.invert_y = invert_y
        self.trajectory: list[tuple[float, float, float]] = []
        self.selected_seed_index: int | None = None
        self.seed_points: list[tuple[float, float, bool]] = []
        self.injection_site_points: list[tuple[float, float]] = []
        self.quick_location_points: list[tuple[str, float, float]] = []
        self.borehole_points: list[tuple[float, float, float, bool]] = []
        self.anchor_point: tuple[float, float] | None = None
        self.bregma_point: tuple[float, float] | None = None
        self.needle_point: tuple[float, float] | None = None
        self.frozen_points: list[bool] = []
        self.current_point: tuple[float, float] | None = None
        self.freeze_mode = False
        self.unfreeze_mode = False
        self.mode_label = ""
        self._freeze_cursor = self._circle_cursor(QColor("#2563eb"))
        self._unfreeze_cursor = self._circle_cursor(QColor("#f97316"))
        self._trajectory_screen_points: list[QPointF] = []
        self._seed_screen_points: list[QPointF] = []
        self._borehole_screen_points: list[QPointF] = []
        self._inner_ring_screen_points: list[QPointF] = []
        self._coordinate_bounds: tuple[float, float, float, float] | None = None
        self.overlay_image: QImage | None = None
        self.overlay_calibration: dict[str, object] | None = None
        self.coordinate_mode_bregma = False
        self.zoom_level = 1.0
        self.view_focus_points: list[tuple[float, float]] | None = None
        self.navigation_enabled = False
        self.add_site_mode = False
        self.navigation_zoom = 1.0
        self._minimum_navigation_zoom = 1.0
        self.navigation_pan = QPointF(0.0, 0.0)
        self._pan_anchor: QPointF | None = None
        self._pan_dragged = False
        self._pan_start = QPointF(0.0, 0.0)
        self._draw_rect: QRectF | None = None
        self.setMinimumHeight(360)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

    def set_overlay_image(self, image: QImage | None, calibration: dict[str, object] | None = None) -> None:
        self.overlay_image = image
        self.overlay_calibration = calibration
        self.update()

    def set_coordinate_mode_bregma(self, enabled: bool) -> None:
        self.coordinate_mode_bregma = enabled
        self.update()

    def set_zoom_level(self, level: float) -> None:
        self.zoom_level = max(0.0, min(1.0, level))
        self.update()

    def set_view_focus_points(self, points: list[tuple[float, float]] | None) -> None:
        self.view_focus_points = points
        self.update()

    def set_navigation_enabled(self, enabled: bool) -> None:
        self.navigation_enabled = enabled
        self._update_navigation_cursor()

    def set_add_site_mode(self, enabled: bool) -> None:
        self.add_site_mode = enabled
        self._pan_anchor = None
        self._update_navigation_cursor()

    def _update_navigation_cursor(self) -> None:
        if self.freeze_mode:
            self.setCursor(self._freeze_cursor)
        elif self.unfreeze_mode:
            self.setCursor(self._unfreeze_cursor)
        else:
            self.setCursor(Qt.CrossCursor if self.add_site_mode else Qt.OpenHandCursor if self.navigation_enabled else Qt.ArrowCursor)

    @staticmethod
    def _circle_cursor(color: QColor) -> QCursor:
        pixmap = QPixmap(24, 24)
        pixmap.fill(Qt.transparent)
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(QPen(color, 2.5))
        painter.setBrush(Qt.NoBrush)
        painter.drawEllipse(QRectF(3.5, 3.5, 17.0, 17.0))
        painter.end()
        return QCursor(pixmap, 12, 12)

    def _position_to_coordinates(self, position) -> tuple[float, float] | None:
        if self._coordinate_bounds is None or self._draw_rect is None or not self._draw_rect.contains(position):
            return None
        min_x, max_x, min_y, max_y = self._coordinate_bounds
        x_fraction = (position.x() - self._draw_rect.left()) / max(1.0, self._draw_rect.width())
        y_fraction = (position.y() - self._draw_rect.top()) / max(1.0, self._draw_rect.height())
        x = min_x + x_fraction * (max_x - min_x)
        y = min_y + y_fraction * (max_y - min_y) if self.invert_y else max_y - y_fraction * (max_y - min_y)
        return float(x), float(y)

    def reset_navigation(self) -> None:
        self.navigation_zoom = 1.0
        self.navigation_pan = QPointF(0.0, 0.0)
        self.update()

    def hasHeightForWidth(self) -> bool:  # noqa: N802
        return True

    def heightForWidth(self, width: int) -> int:  # noqa: N802
        return width

    def set_data(
        self,
        trajectory: list[tuple[float, float, float]],
        seed_points: list[tuple[float, float, bool]],
        frozen_points: list[bool] | None = None,
        current_point: tuple[float, float] | None = None,
        injection_sites: list[tuple[float, float]] | None = None,
        anchor_point: tuple[float, float] | None = None,
        bregma_point: tuple[float, float] | None = None,
        selected_seed_index: int | None = None,
        quick_locations: list[tuple[str, float, float]] | None = None,
        borehole_points: list[tuple[float, float, float, bool]] | None = None,
        needle_point: tuple[float, float] | None = None,
    ) -> None:
        self.trajectory = trajectory
        self.seed_points = seed_points
        self.injection_site_points = injection_sites or []
        self.anchor_point = anchor_point
        self.bregma_point = bregma_point
        self.needle_point = needle_point
        self.quick_location_points = quick_locations or []
        self.borehole_points = borehole_points or []
        self.selected_seed_index = selected_seed_index
        self.frozen_points = frozen_points or [False] * len(trajectory)
        self.current_point = current_point
        self.update()

    def set_freeze_mode(self, enabled: bool) -> None:
        self.freeze_mode = enabled
        if enabled:
            self.unfreeze_mode = False
        self._update_navigation_cursor()
        self.update()

    def set_unfreeze_mode(self, enabled: bool) -> None:
        self.unfreeze_mode = enabled
        if enabled:
            self.freeze_mode = False
        self._update_navigation_cursor()
        self.update()

    def mousePressEvent(self, event) -> None:  # noqa: N802
        if self.freeze_mode and event.button() == Qt.LeftButton:
            self._emit_nearest_trajectory_index(event.position(), freeze=True)
            event.accept()
            return
        if self.unfreeze_mode and event.button() == Qt.LeftButton:
            self._emit_nearest_trajectory_index(event.position(), freeze=False)
            event.accept()
            return
        if self.navigation_enabled and event.button() == Qt.LeftButton:
            self._pan_anchor = event.position()
            self._pan_dragged = False
            self._pan_start = QPointF(self.navigation_pan)
            self.setCursor(Qt.CrossCursor if self.add_site_mode else Qt.ClosedHandCursor)
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event) -> None:  # noqa: N802
        if self._pan_anchor is not None and event.button() == Qt.LeftButton:
            coordinates = self._position_to_coordinates(event.position()) if self.add_site_mode and not self._pan_dragged else None
            if not self._pan_dragged and not self.add_site_mode and self._seed_screen_points:
                nearest_index = min(
                    range(len(self._seed_screen_points)),
                    key=lambda index: math.hypot(
                        self._seed_screen_points[index].x() - event.position().x(),
                        self._seed_screen_points[index].y() - event.position().y(),
                    ),
                )
                point = self._seed_screen_points[nearest_index]
                if math.hypot(point.x() - event.position().x(), point.y() - event.position().y()) <= 14:
                    self.trajectory_point_selected.emit(nearest_index)
            self._pan_anchor = None
            self._update_navigation_cursor()
            if coordinates is not None:
                self.location_clicked.emit(*coordinates)
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def wheelEvent(self, event) -> None:  # noqa: N802
        if self.navigation_enabled and event.angleDelta().y():
            steps = event.angleDelta().y() / 120.0
            minimum_zoom = self._minimum_navigation_zoom
            self.navigation_zoom = max(minimum_zoom, min(20.0, self.navigation_zoom * (1.25 ** steps)))
            # At the fully zoomed-out limit show the complete skull, rather
            # than a panned crop of it.
            if self.navigation_zoom <= minimum_zoom + 1e-6:
                self.navigation_pan = QPointF(0.0, 0.0)
            self.update()
            event.accept()
            return
        super().wheelEvent(event)

    def mouseMoveEvent(self, event) -> None:  # noqa: N802
        if self._pan_anchor is not None and self._coordinate_bounds is not None and self._draw_rect is not None:
            min_x, max_x, min_y, max_y = self._coordinate_bounds
            dx = event.position().x() - self._pan_anchor.x()
            dy = event.position().y() - self._pan_anchor.y()
            if not self._pan_dragged and abs(dx) + abs(dy) < QApplication.startDragDistance():
                event.accept()
                return
            self._pan_dragged = True
            self.setCursor(Qt.ClosedHandCursor)
            span_x = max_x - min_x
            span_y = max_y - min_y
            self.navigation_pan = QPointF(
                self._pan_start.x() - dx / max(1.0, self._draw_rect.width()) * span_x,
                self._pan_start.y() + dy / max(1.0, self._draw_rect.height()) * span_y * (-1.0 if self.invert_y else 1.0),
            )
            self.update()
            event.accept()
            return
        if self.freeze_mode and event.buttons() & Qt.LeftButton:
            self._emit_nearest_trajectory_index(event.position(), freeze=True)
            event.accept()
            return
        if self.unfreeze_mode and event.buttons() & Qt.LeftButton:
            self._emit_nearest_trajectory_index(event.position(), freeze=False)
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseDoubleClickEvent(self, event) -> None:  # noqa: N802
        if event.button() == Qt.LeftButton:
            # The first release already added the site. Consume the double
            # click and following release without adding again or moving.
            self._pan_anchor = None
            self._update_navigation_cursor()
            if not self.add_site_mode:
                coordinates = self._position_to_coordinates(event.position())
                if coordinates is not None:
                    self.location_double_clicked.emit(*coordinates)
            event.accept()
            return
        super().mouseDoubleClickEvent(event)

    def _emit_nearest_trajectory_index(self, position, freeze: bool) -> None:
        if self.borehole_points:
            nearest_index = None
            nearest_distance = 18.0
            for index, point in enumerate(self._borehole_screen_points):
                distance = math.hypot(point.x() - position.x(), point.y() - position.y())
                if distance <= nearest_distance:
                    nearest_index = index
                    nearest_distance = distance
            if nearest_index is not None:
                (self.borehole_freeze_drawn if freeze else self.borehole_unfreeze_drawn).emit(nearest_index)
            return
        if not self._trajectory_screen_points:
            return
        nearest_index = None
        nearest_distance = 18.0
        for index, point in enumerate(self._trajectory_screen_points):
            dx = point.x() - position.x()
            dy = point.y() - position.y()
            distance = math.hypot(dx, dy)
            if distance <= nearest_distance:
                nearest_distance = distance
                nearest_index = index
        if nearest_index is not None:
            if freeze:
                self.freeze_drawn.emit(nearest_index)
            else:
                self.unfreeze_drawn.emit(nearest_index)

    def paintEvent(self, _event) -> None:  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.fillRect(self.rect(), QColor("#fbfcfa"))

        pad = 24
        available_rect = self.rect().adjusted(pad, pad, -pad, -pad)
        side = min(available_rect.width(), available_rect.height())
        draw_rect = QRectF(
            available_rect.left() + (available_rect.width() - side) / 2.0,
            available_rect.top() + (available_rect.height() - side) / 2.0,
            side,
            side,
        )
        self._draw_rect = draw_rect

        painter.setPen(QPen(QColor("#cad7cb"), 1))
        painter.setBrush(QColor("#ffffff"))
        painter.drawRoundedRect(draw_rect, 16, 16)
        overlay_visible = self.overlay_image is not None and self.coordinate_mode_bregma
        overlay_hidden_for_axis = self.overlay_image is not None and not self.coordinate_mode_bregma
        if (
            not self.trajectory
            and not self.seed_points
            and not self.injection_site_points
            and not self.quick_location_points
            and not self.borehole_points
            and self.anchor_point is None
            and self.bregma_point is None
            and self.needle_point is None
            and self.current_point is None
            and not overlay_visible
        ):
            self._coordinate_bounds = None
            painter.setPen(QColor("#8b9a8d"))
            message = "No trajectory yet"
            if overlay_hidden_for_axis:
                message += "\nSwitch to Bregma reference mode to display overlay."
            painter.drawText(self.rect(), Qt.AlignCenter, message)
            return

        xs = ([p[0] for p in self.trajectory] + [s[0] for s in self.seed_points]
              + [p[0] for p in self.injection_site_points]
              + [p[1] for p in self.quick_location_points]
              + [p[0] for p in self.borehole_points])
        ys = ([p[1] for p in self.trajectory] + [s[1] for s in self.seed_points]
              + [p[1] for p in self.injection_site_points]
              + [p[2] for p in self.quick_location_points]
              + [p[1] for p in self.borehole_points])
        if self.anchor_point is not None:
            xs.append(self.anchor_point[0])
            ys.append(self.anchor_point[1])
        if self.bregma_point is not None:
            xs.append(self.bregma_point[0])
            ys.append(self.bregma_point[1])
        if self.view_focus_points:
            xs = [point[0] for point in self.view_focus_points]
            ys = [point[1] for point in self.view_focus_points]
        overlay_bounds = None
        if overlay_visible and self.overlay_calibration:
            bregma = self.overlay_calibration.get("bregma_pixel")
            lambda_pixel = self.overlay_calibration.get("lambda_pixel")
            distance_mm = float(self.overlay_calibration.get("bregma_to_lambda_mm", 3.9))
            if isinstance(bregma, list) and isinstance(lambda_pixel, list) and len(bregma) == 2 and len(lambda_pixel) == 2:
                pixel_distance = math.hypot(lambda_pixel[0] - bregma[0], lambda_pixel[1] - bregma[1])
                if pixel_distance > 0:
                    mm_per_pixel = distance_mm / pixel_distance
                    overlay_bounds = (
                        -bregma[0] * mm_per_pixel,
                        (self.overlay_image.width() - bregma[0]) * mm_per_pixel,
                        -(self.overlay_image.height() - bregma[1]) * mm_per_pixel,
                        bregma[1] * mm_per_pixel,
                    )
        if overlay_bounds is not None and (not xs or self.zoom_level < 1.0):
            if not xs:
                xs = [overlay_bounds[0], overlay_bounds[1]]
                ys = [overlay_bounds[2], overlay_bounds[3]]
            elif self.zoom_level < 1.0:
                trajectory_bounds = (min(xs), max(xs), min(ys), max(ys))
                xs = [
                    overlay_bounds[0] + self.zoom_level * (trajectory_bounds[0] - overlay_bounds[0]),
                    overlay_bounds[1] + self.zoom_level * (trajectory_bounds[1] - overlay_bounds[1]),
                ]
                ys = [
                    overlay_bounds[2] + self.zoom_level * (trajectory_bounds[2] - overlay_bounds[2]),
                    overlay_bounds[3] + self.zoom_level * (trajectory_bounds[3] - overlay_bounds[3]),
                ]
        if self.current_point is not None and self.needle_point is None:
            xs.append(self.current_point[0])
            ys.append(self.current_point[1])
        if self.needle_point is not None:
            xs.append(self.needle_point[0])
            ys.append(self.needle_point[1])
        min_x, max_x = min(xs), max(xs)
        min_y, max_y = min(ys), max(ys)
        if math.isclose(min_x, max_x):
            min_x -= 1.0
            max_x += 1.0
        if math.isclose(min_y, max_y):
            min_y -= 1.0
            max_y += 1.0

        span_x = max_x - min_x
        span_y = max_y - min_y
        base_uniform_span = max(span_x, span_y) * 1.3
        base_cx = (min_x + max_x) / 2.0
        base_cy = (min_y + max_y) / 2.0
        self._minimum_navigation_zoom = 1.0
        if overlay_bounds is not None:
            overlay_min_x, overlay_max_x, overlay_min_y, overlay_max_y = overlay_bounds
            full_skull_span = 2.0 * max(
                abs(overlay_min_x - base_cx),
                abs(overlay_max_x - base_cx),
                abs(overlay_min_y - base_cy),
                abs(overlay_max_y - base_cy),
            )
            if full_skull_span > 0:
                self._minimum_navigation_zoom = min(1.0, base_uniform_span / full_skull_span)
        uniform_span = base_uniform_span / self.navigation_zoom
        cx = base_cx + self.navigation_pan.x()
        cy = base_cy + self.navigation_pan.y()
        min_x = cx - uniform_span / 2.0
        max_x = cx + uniform_span / 2.0
        min_y = cy - uniform_span / 2.0
        max_y = cy + uniform_span / 2.0
        self._coordinate_bounds = (min_x, max_x, min_y, max_y)

        def map_point(x: float, y: float) -> QPointF:
            px = draw_rect.left() + (x - min_x) / (max_x - min_x) * draw_rect.width()
            normalized_y = (y - min_y) / (max_y - min_y)
            if self.invert_y:
                py = draw_rect.top() + normalized_y * draw_rect.height()
            else:
                py = draw_rect.bottom() - normalized_y * draw_rect.height()
            return QPointF(px, py)

        if overlay_visible and self.overlay_calibration:
            calibration = self.overlay_calibration
            bregma = calibration.get("bregma_pixel")
            lambda_pixel = calibration.get("lambda_pixel")
            distance_mm = float(calibration.get("bregma_to_lambda_mm", 3.9))
            if isinstance(bregma, list) and isinstance(lambda_pixel, list) and len(bregma) == 2 and len(lambda_pixel) == 2:
                pixel_distance = math.hypot(lambda_pixel[0] - bregma[0], lambda_pixel[1] - bregma[1])
                if pixel_distance > 0 and distance_mm > 0:
                    mm_per_pixel = distance_mm / pixel_distance
                    left_mm = -bregma[0] * mm_per_pixel
                    right_mm = (self.overlay_image.width() - bregma[0]) * mm_per_pixel
                    top_mm = bregma[1] * mm_per_pixel
                    bottom_mm = -(self.overlay_image.height() - bregma[1]) * mm_per_pixel
                    overlay_top_left = map_point(left_mm, top_mm)
                    overlay_bottom_right = map_point(right_mm, bottom_mm)
                    painter.save()
                    painter.setOpacity(0.42)
                    painter.drawImage(QRectF(overlay_top_left, overlay_bottom_right), self.overlay_image)
                    painter.restore()

        self._trajectory_screen_points = [map_point(point[0], point[1]) for point in self.trajectory]
        self._seed_screen_points = [map_point(point[0], point[1]) for point in self.seed_points]
        self._borehole_screen_points = [map_point(point[0], point[1]) for point in self.borehole_points]
        if self.trajectory:
            center_x = sum(point[0] for point in self.trajectory) / len(self.trajectory)
            center_y = sum(point[1] for point in self.trajectory) / len(self.trajectory)
            self._inner_ring_screen_points = []
            for point in self.trajectory:
                dx = point[0] - center_x
                dy = point[1] - center_y
                self._inner_ring_screen_points.append(map_point(center_x + dx * 0.88, center_y + dy * 0.88))
        else:
            self._inner_ring_screen_points = []

        if len(self.trajectory) > 1:
            for index, (start, end) in enumerate(zip(self.trajectory[:-1], self.trajectory[1:])):
                progress = max(0.0, min(1.0, (start[2] + end[2]) / 2.0))
                red = int(235 + progress * 20)
                green = int(215 - progress * 160)
                blue = int(70 - progress * 50)
                painter.setPen(QPen(QColor(red, green, max(0, blue)), 6))
                painter.drawLine(map_point(start[0], start[1]), map_point(end[0], end[1]))

        if len(self._inner_ring_screen_points) > 1:
            for index, (start, end) in enumerate(zip(self._inner_ring_screen_points[:-1], self._inner_ring_screen_points[1:])):
                frozen = index < len(self.frozen_points) and self.frozen_points[index]
                painter.setPen(QPen(QColor("#2563eb" if frozen else "#16a34a"), 12 if frozen else 4))
                painter.drawLine(start, end)

        for idx, (x, y) in enumerate(self.injection_site_points, start=1):
            pt = map_point(x, y)
            painter.setPen(QPen(QColor("#6b21a8"), 2))
            painter.setBrush(QColor("#d8b4fe"))
            painter.drawEllipse(pt, 8, 8)
            painter.setPen(QColor("#3b0764"))
            painter.drawText(QRectF(pt.x() - 6, pt.y() - 8, 12, 16), Qt.AlignCenter, str(idx))

        quick_colors = {"A": QColor("#059669"), "B": QColor("#2563eb"), "C": QColor("#d4a900")}
        for name, x, y in self.quick_location_points:
            pt = map_point(x, y)
            color = quick_colors.get(name, QColor("#475569"))
            painter.setPen(QPen(color.darker(125), 2))
            painter.setBrush(color)
            painter.drawEllipse(pt, 9, 9)
            painter.setPen(QColor("#ffffff"))
            painter.drawText(QRectF(pt.x() - 7, pt.y() - 8, 14, 16), Qt.AlignCenter, name)

        if self.borehole_points:
            for x, y, _depth, frozen in self.borehole_points:
                pt = map_point(x, y)
                painter.setPen(QPen(QColor("#374151" if frozen else "#7c2d12"), 2))
                painter.setBrush(QColor("#9ca3af" if frozen else "#fdba74"))
                painter.drawEllipse(pt, 5.5 if frozen else 4.5, 5.5 if frozen else 4.5)

        # Seed markers are deliberately painted above boreholes and quick
        # locations, since a generated hole can overlap a seed exactly.
        for idx, (x, y, sampled) in enumerate(self.seed_points, start=1):
            pt = map_point(x, y)
            color = QColor("#16a34a" if sampled else "#dd6e42")
            selected = idx - 1 == self.selected_seed_index
            if selected:
                painter.setPen(QPen(QColor("#1d4ed8"), 3))
                painter.setBrush(Qt.NoBrush)
                painter.drawEllipse(pt, 10, 10)
            painter.setPen(QPen(QColor("#ffffff"), 1.5))
            painter.setBrush(color)
            painter.drawEllipse(pt, 6, 6)
            painter.setPen(color)
            painter.drawText(pt + QPointF(8, -8), f"{idx} [{x:.2f}, {y:.2f}]")

        if self.anchor_point is not None:
            pt = map_point(self.anchor_point[0], self.anchor_point[1])
            anchor_color = QColor("#2563eb")
            painter.setPen(QPen(anchor_color, 3, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
            painter.setBrush(Qt.NoBrush)
            # A font-independent anchor icon: ring, shank, stock, and flukes.
            painter.drawEllipse(pt + QPointF(0, -7), 2.5, 2.5)
            painter.drawLine(pt + QPointF(0, -4), pt + QPointF(0, 9))
            painter.drawLine(pt + QPointF(-8, 1), pt + QPointF(8, 1))
            painter.drawLine(pt + QPointF(0, 9), pt + QPointF(-8, 4))
            painter.drawLine(pt + QPointF(0, 9), pt + QPointF(8, 4))
            painter.setPen(QColor("#1d4ed8"))
            painter.drawText(pt + QPointF(11, -10), "Anchor")

        if self.current_point is not None:
            pt = map_point(self.current_point[0], self.current_point[1])
            marker_pen = QPen(QColor("#dc2626" if self.coordinate_mode_bregma else "#1f2937"), 4)
            painter.setPen(marker_pen)
            painter.drawLine(pt + QPointF(-10, -10), pt + QPointF(10, 10))
            painter.drawLine(pt + QPointF(-10, 10), pt + QPointF(10, -10))

        if self.needle_point is not None:
            pt = map_point(self.needle_point[0], self.needle_point[1])
            needle_color = QColor("#facc15")
            painter.setPen(QPen(QColor("#854d0e"), 2.5))
            painter.setBrush(needle_color)
            painter.drawEllipse(pt, 8.0, 8.0)
            painter.setPen(QColor("#854d0e"))
            painter.drawText(pt + QPointF(11, -9), "Needle")

        if self.bregma_point is not None:
            pt = map_point(self.bregma_point[0], self.bregma_point[1])
            painter.setPen(QPen(QColor("#ffffff"), 1.5))
            painter.setBrush(QColor("#111111"))
            painter.drawEllipse(pt, 6.0, 6.0)

        if overlay_hidden_for_axis:
            painter.setPen(QColor("#6b7280"))
            painter.drawText(
                self.rect().adjusted(10, 8, -10, -8),
                Qt.AlignHCenter | Qt.AlignTop,
                "Switch to Bregma reference mode to display overlay.",
            )

        if self.mode_label:
            painter.save()
            mode_font = painter.font()
            mode_font.setPixelSize(66)  # 3x the 22 px status-information font.
            mode_font.setBold(True)
            painter.setFont(mode_font)
            painter.setPen(QColor("#b23a48" if self.freeze_mode else "#1d4ed8"))
            banner_rect = self.rect().adjusted(8, 6, -8, 0)
            painter.drawText(banner_rect, Qt.AlignHCenter | Qt.AlignTop, self.mode_label)
            painter.restore()


class DepthLegendWidget(QWidget):
    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        self.skull_thickness_mm = 0.25
        self.target_depth_mm = 0.0
        self.scale_max_mm = 0.25
        self.current_depth_ratio: float | None = None
        self.setMinimumWidth(90)
        self.setMaximumWidth(90)
        self.setMinimumHeight(260)
        self.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Expanding)

    def set_depth_scale(self, skull_thickness_mm: float, target_depth_mm: float) -> None:
        self.skull_thickness_mm = max(0.001, float(skull_thickness_mm))
        self.target_depth_mm = max(0.0, float(target_depth_mm))
        self.scale_max_mm = max(self.skull_thickness_mm, self.target_depth_mm)
        self.update()

    def set_current_depth_ratio(self, current_depth_ratio: float | None) -> None:
        self.current_depth_ratio = current_depth_ratio
        self.update()

    def paintEvent(self, _event) -> None:  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.fillRect(self.rect(), QColor("#fbfcfa"))
        bar_rect = QRectF(24, 24, 18, max(120, self.height() - 56))
        for idx in range(int(bar_rect.height())):
            ratio = idx / max(1.0, bar_rect.height() - 1.0)
            red = int(235 + ratio * 20)
            green = int(215 - ratio * 160)
            blue = int(70 - ratio * 50)
            painter.setPen(QPen(QColor(red, green, max(0, blue)), 1))
            y = bar_rect.top() + idx
            painter.drawLine(QPointF(bar_rect.left(), y), QPointF(bar_rect.right(), y))
        painter.setPen(QColor("#496052"))
        painter.drawRect(bar_rect)
        painter.drawText(QRectF(0, 4, self.width(), 18), Qt.AlignHCenter, "Depth")
        painter.drawText(QRectF(48, bar_rect.top() - 6, self.width() - 50, 20), Qt.AlignLeft | Qt.AlignVCenter, "0 mm")
        painter.drawText(
            QRectF(48, bar_rect.bottom() - 10, self.width() - 50, 28),
            Qt.AlignLeft | Qt.AlignVCenter,
            f"{self.scale_max_mm:.2f} mm",
        )
        if self.scale_max_mm > self.skull_thickness_mm + 1e-9:
            skull_y = bar_rect.top() + (self.skull_thickness_mm / self.scale_max_mm) * bar_rect.height()
            painter.setPen(QPen(QColor("#496052"), 2))
            painter.drawLine(QPointF(bar_rect.left() - 4, skull_y), QPointF(bar_rect.right() + 4, skull_y))
        if self.current_depth_ratio is not None:
            ratio = max(0.0, min(1.0, self.current_depth_ratio))
            y = bar_rect.top() + ratio * bar_rect.height()
            painter.setPen(QPen(QColor("#111111"), 2))
            painter.drawLine(QPointF(bar_rect.left() - 6, y), QPointF(bar_rect.right() + 6, y))


class PlungerGaugeWidget(QWidget):
    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        self.position_nl: float | None = None
        self.maximum_nl = 5000.0
        self.setMinimumWidth(92)
        self.setMaximumWidth(92)
        self.setMinimumHeight(180)
        self.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Expanding)

    def set_position(self, position_nl: float | None) -> None:
        self.position_nl = position_nl
        self.update()

    def paintEvent(self, _event) -> None:  # noqa: N802
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.fillRect(self.rect(), QColor("#ffffff"))

        top = 28.0
        bottom = max(top + 120.0, self.height() - 48.0)
        axis_x = 36.0
        painter.setPen(QPen(QColor("#1f2937"), 1))
        painter.drawLine(QPointF(axis_x, top), QPointF(axis_x, bottom))

        for value in range(0, int(self.maximum_nl) + 1, 100):
            ratio = value / self.maximum_nl
            y = bottom - ratio * (bottom - top)
            is_major = value % 500 == 0
            tick_length = 10 if is_major else 5
            painter.setPen(QPen(QColor("#1f2937"), 1))
            painter.drawLine(QPointF(axis_x, y), QPointF(axis_x + tick_length, y))
            if is_major:
                painter.drawText(QRectF(axis_x + 14, y - 8, 40, 16), Qt.AlignLeft | Qt.AlignVCenter, str(value))

        painter.drawText(QRectF(axis_x + 12, 4, 42, 18), Qt.AlignRight | Qt.AlignVCenter, "nl")

        if self.position_nl is not None:
            value = max(0.0, min(self.maximum_nl, self.position_nl))
            ratio = value / self.maximum_nl
            y = bottom - ratio * (bottom - top)
            painter.setPen(QPen(QColor("#1d4ed8"), 6))
            painter.drawLine(QPointF(axis_x - 6, top), QPointF(axis_x - 6, y))
            painter.setPen(QColor("#1d4ed8"))
            painter.drawText(QRectF(4, self.height() - 28, self.width() - 8, 24), Qt.AlignCenter, f"{self.position_nl:.0f}")
        else:
            painter.setPen(QColor("#6b7280"))
            painter.drawText(QRectF(4, self.height() - 28, self.width() - 8, 24), Qt.AlignCenter, "--")


class CraniotomyWindow(QMainWindow):
    status_signal = Signal(str)
    drill_auto_stop_finished_signal = Signal(object, object, object, bool)
    redraw_signal = Signal()
    drill_progress_signal = Signal(int)
    injection_progress_signal = Signal(int, str)
    injection_site_progress_signal = Signal(int)
    sequence_step_signal = Signal(int)
    active_injection_site_signal = Signal(int)
    injection_finished_signal = Signal(str)
    drill_round_finished_signal = Signal(str)
    benchmark_finished_signal = Signal(str)
    syringe_position_signal = Signal(object)
    manual_syringe_queue_finished_signal = Signal(object)
    syringe_limit_warning_signal = Signal(str)
    block_prompt_signal = Signal()
    repeat_injection_site_signal = Signal(int)
    insertion_confirmation_signal = Signal()
    pbs_removal_confirmation_signal = Signal()
    injection_pause_state_signal = Signal(bool)
    beep_signal = Signal()
    validation_move_position_signal = Signal(object)
    keyboard_move_finished_signal = Signal(object)
    single_hole_progress_signal = Signal(float)
    single_hole_status_signal = Signal(str)
    single_hole_finished_signal = Signal(str, float, str)
    drill_recovery_finished_signal = Signal(bool, str)
    impedance_read_signal = Signal(object, object, object)
    impedance_monitor_finished_signal = Signal(object, bool, object)

    def __init__(self, controller=None) -> None:
        super().__init__()
        self.controller = controller or StereoDriveController()
        self.drill_recovery_thread: threading.Thread | None = None
        self.drill_recovery_active = False
        global _active_event_log
        self.event_log = _active_event_log or EventLog(_user_app_data_root() / "app-events.jsonl")
        _active_event_log = self.event_log
        _install_exception_event_logging()
        self.event_log.write(
            "app.start",
            mode="live" if self.controller.live else "simulation",
            process_id=os.getpid(),
        )
        self.setWindowTitle("Neurostar — Direct USB API Planner · "+("LIVE (calibration required)" if self.controller.live else "SIMULATION"))
        self.seeds: list[SeedPoint] = []
        self.trajectory: list[tuple[float, float, float]] = []
        self.borehole_depths: list[float] = []
        self.borehole_signature: list[tuple[float, float, float]] = []
        self.frozen_boreholes: list[bool | None] = []
        self.craniotomy_surface_validated: list[bool] = []
        self.selected_craniotomy_point_index: int | None = None  # selected seed index
        self.drilled_depths: list[float] = []
        self.frozen_points: list[bool] = []
        self.current_seed_index: int | None = None
        self.current_action = "No trajectory yet"
        self.move_speed_step_mm = DEFAULT_MOVE_SPEED_MM
        self._keyboard_move_queue = []
        self._keyboard_move_active = False
        self._keyboard_move_cancelled = False
        self._keyboard_move_current_axis = None
        self._keyboard_move_current_positive = None
        self._keyboard_move_resume_after_cancel = False
        self._estimated_move = None
        self._keyboard_move_lock = threading.Lock()
        self._move_speed_audio_sink = None
        self._move_speed_audio_buffer = None
        self._move_speed_audio_cleanup = QTimer(self)
        self._move_speed_audio_cleanup.setSingleShot(True)
        self._move_speed_audio_cleanup.timeout.connect(self._stop_move_speed_tone)
        self.movement_key_bindings = {
            "speed_decrease": int(Qt.Key.Key_Shift),
            "speed_increase": int(Qt.Key.Key_Ccedilla),
            "ml_left": int(Qt.Key.Key_Left),
            "ml_right": int(Qt.Key.Key_Right),
            "ap_anterior": int(Qt.Key.Key_Up),
            "ap_posterior": int(Qt.Key.Key_Down),
            "dv_up": int(Qt.Key.Key_PageUp),
            "dv_down": int(Qt.Key.Key_PageDown),
            "drill_toggle": int(Qt.Key.Key_D),
        }
        self.syringe_key_bindings = {
            "volume_down": int(Qt.Key.Key_F1),
            "volume_up": int(Qt.Key.Key_F2),
            "syringe_up": int(Qt.Key.Key_F3),
            "syringe_down": int(Qt.Key.Key_F4),
            "stop_injection": int(Qt.Key.Key_Escape),
        }
        self.drill_pause_requested = threading.Event()
        self.drill_stop_requested = threading.Event()
        self.drill_thread: threading.Thread | None = None
        self.single_hole_pause_requested = threading.Event()
        self.single_hole_cancel_requested = threading.Event()
        self._single_hole_auto_stop = threading.Event()
        self._single_hole_hold_axis = None
        self.single_hole_thread: threading.Thread | None = None
        self.single_hole_origin_axis: tuple[float, float, float] | None = None
        self.single_hole_safe_retract_axis: tuple[float, float, float] | None = None
        self.single_hole_current_depth_mm = 0.0
        self.single_hole_paused = False
        self._single_hole_target_update_pending = False
        self.drill_completed_points = 0
        self.drilling_progress_reset_requires_ack = False
        self._preserve_drilling_progress_on_max_depth_change = False
        self.restart_drill_round_after_pause = False
        self.pending_max_depth_adjustment: float | None = None
        self.drill_round_started_at: float | None = None
        self.drill_round_target_seconds: float = 0.0
        self.active_surface_dv: float | None = None
        self.active_depth_ratio: float | None = None
        self.active_drill_depth_mm: float | None = None
        self.current_target_depth_mm = 0.0
        self.drilling_paused = False
        self.benchmark_thread: threading.Thread | None = None
        self.direct_operation_thread: threading.Thread | None = None
        self.manual_injection_volume_nl = DEFAULT_INJECTION_VOLUME_NL
        self.syringe_position_nl: float | None = None
        self.syringe_position_lock = threading.Lock()
        self._manual_syringe_queue = []
        self._manual_syringe_queue_lock = threading.Lock()
        self._manual_syringe_queue_active = False
        self._manual_syringe_queue_cancelled = False
        self._manual_syringe_queue_projected_nl: float | None = None
        self._manual_syringe_active_step = None
        self._manual_syringe_thread: threading.Thread | None = None
        self.coordinate_mode = "axis"
        self.craniotomy_coordinate_system = "bregma"
        self.injection_sites_coordinate_system = "bregma"
        self.validation_clearance_mm = 0.5
        self.home_axis: tuple[float, float, float] | None = None
        self.work_axis: tuple[float, float, float] | None = None
        # GUI reference landmarks are planner coordinates layered on top of
        # the mechanical Axis frame.  They are deliberately separate from
        # USB calibration and API motion state.
        self.lambda_axis: tuple[float, float, float] | None = None
        self.lambda_bregma: tuple[float, float, float] | None = None
        self.animal_number: str | None = None
        self.craniotomy_center_dv: float | None = None
        self._session_log_dirty = False
        self.axis_zero_reference = None
        self.direct_control_settings = {}
        self._direct_control_settings_loaded = False
        self._cancelled_nudge_direction: tuple[str, bool] | None = None
        self.bregma_axis: tuple[float, float, float] | None = None
        self.bregma_yaw_deg = 0.0
        self.anchor_axis: tuple[float, float, float] | None = None
        self.anchor_bregma: tuple[float, float, float] | None = None
        self.anchor2_axis: tuple[float, float, float] | None = None
        self.anchor2_bregma: tuple[float, float, float] | None = None
        self.anchor_reference_axis: tuple[float, float, float] | None = None
        self.anchor2_reference_axis: tuple[float, float, float] | None = None
        self.injection_sites: list[InjectionSite] = []
        self.injection_export_records: list[dict[str, object]] = []
        self._active_injection_record_start = 0
        self._last_live_display_text: tuple[str, str, str] | None = None
        self._last_live_position: tuple[float, float, float] | None = None
        self._last_live_map_position: tuple[float, float] | None = None
        self._last_live_redraw_at = 0.0
        self.recent_injection_grid_configs: list[dict[str, object]] = []
        self.nudge_all_sites_active = False
        self._nudge_mode_saved_enabled: dict[QWidget, bool] | None = None
        self.validation_modal_active = False
        self.validation_move_active = False
        self.validation_move_cancel_callback = None
        self.quick_locations: dict[str, StoredLocation] = {}
        self.named_locations: dict[str, StoredLocation] = {}
        self.injection_thread: threading.Thread | None = None
        self._injection_sequence_saved_enabled: dict[QWidget, bool] | None = None
        self._drilling_sequence_saved_enabled: dict[QWidget, bool] | None = None
        self.injection_pause_requested = threading.Event()
        self.injection_stop_requested = threading.Event()
        self.block_prompt_event: threading.Event | None = None
        self.block_prompt_result = "clear"
        self.repeat_injection_site_event: threading.Event | None = None
        self.repeat_injection_site_result = False
        self.insertion_confirmation_event: threading.Event | None = None
        self.insertion_confirmation_result = "pause"
        self.pbs_removal_confirmation_event: threading.Event | None = None
        self.pbs_removal_confirmation_result = "pause"
        self.warning_auto_confirm_stop = threading.Event()
        # Impedance is rendered in the Drill Hole tab.  Keep these references
        # available while the tab UI is being built so the readout can be
        # created there rather than in the global header.
        self._impedance_drive = None
        # Impedance monitoring is opt-in.  Keeping it off at startup avoids
        # competing status exchanges with motion commands; enabling it from
        # either live-view button explicitly restores polling and Auto-Stop.
        self._impedance_monitoring_enabled = False
        self._impedance_monitor_toggle_pending = False
        self._impedance_pending = False
        self._impedance_failed = False
        self._impedance_plot_dialog = None
        self._impedance_plot_widget = None
        self._impedance_popup_plot = None
        self._impedance_popup_status = None
        self._impedance_tab_plot = None
        self._impedance_tab_status = None
        self._impedance_tab_pitch = None
        self._impedance_popup_pitch = None
        self._impedance_last_sample = None
        self._impedance_last_sample_time = 0.0
        self._impedance_audio = None
        self._impedance_mode_error = None
        self._auto_stop_recovery_pending = False
        self._auto_stop_seen = False
        self._auto_stop_waiting_for_clearance = False
        self._auto_stop_restart_cancelled = threading.Event()
        self._drill_auto_stop_pending = False
        self._auto_stop_default_pending = False
        self._impedance_toggle_requested = False
        self.setWindowTitle("Craniotomy Planner")
        self.setFocusPolicy(Qt.StrongFocus)
        self.resize(1120, 760)
        self.status_signal.connect(self.set_status)
        self.redraw_signal.connect(self.redraw_views)
        self.drill_progress_signal.connect(self.set_drill_completed_points)
        self.injection_progress_signal.connect(self.set_injection_progress)
        self.injection_site_progress_signal.connect(self.set_injection_site_progress)
        self.sequence_step_signal.connect(self.set_active_sequence_step)
        self.active_injection_site_signal.connect(self.set_active_injection_site)
        self.injection_finished_signal.connect(self.finish_injection)
        self.drill_round_finished_signal.connect(self.on_drill_round_finished)
        self.benchmark_finished_signal.connect(self.show_benchmark_results)
        self.syringe_position_signal.connect(self.set_syringe_position)
        self.manual_syringe_queue_finished_signal.connect(self._manual_syringe_queue_finished)
        self.syringe_limit_warning_signal.connect(self.show_syringe_limit_warning)
        self.block_prompt_signal.connect(self.show_block_prompt)
        self.repeat_injection_site_signal.connect(self.show_repeat_injection_site_prompt)
        self.insertion_confirmation_signal.connect(self.show_insertion_confirmation)
        self.pbs_removal_confirmation_signal.connect(self.show_pbs_removal_confirmation)
        self.injection_pause_state_signal.connect(self.set_injection_paused_ui)
        self.beep_signal.connect(self._beep)
        self.validation_move_position_signal.connect(self._set_validation_move_position)
        self.keyboard_move_finished_signal.connect(self._keyboard_move_finished)
        self.drill_recovery_finished_signal.connect(self._finish_drill_state_recovery)
        self._build_ui()
        self._load_last_used_configs()
        self._load_general_settings()
        self.controller.drill_state_timeout_seconds = self.drill_state_timeout_seconds.value()
        self.controller.drill_state_retries = self.drill_state_retries.value()
        self.drill_state_timeout_seconds.valueChanged.connect(self._apply_drill_state_timeout)
        self.drill_state_retries.valueChanged.connect(self._apply_drill_state_retries)
        self.drill_stop_threshold.valueChanged.connect(lambda _value: self._save_general_settings())
        self.drill_stop_threshold.valueChanged.connect(self._sync_impedance_tab_threshold)
        self.drill_round_wait_seconds.valueChanged.connect(
            lambda _value: self._save_general_settings()
        )
        self._load_direct_control_settings()
        if not self.controller.live:
            try:
                self.controller.connect_simulation(
                    speed=int(self.direct_control_settings.get("speed_mm_s", 1)),
                    travel_limits=self.direct_control_settings.get("travel_limits"),
                )
                self.set_status(
                    "In-memory simulation connected at AP/ML/DV 30 mm and piston 2500 nL; "
                    "all simulated commands are enabled and positions reset when the app closes."
                )
            except Exception as exc:
                self.set_status(f"Could not start the in-memory simulator: {exc}")
        self._offer_project_session_restore()
        self._offer_clear_saved_bregma()
        self.restore_saved_window_geometry()
        QApplication.instance().installEventFilter(self)
        self.refresh_live_position()
        QTimer.singleShot(250, self.update_syringe_position_from_scale)
        self.refresh_timer = QTimer(self)
        self.refresh_timer.timeout.connect(self.refresh_live_position)
        self.refresh_timer.start(50)
        self._impedance_audio = ImpedanceAudio(self)
        self._impedance_tab_pitch.setEnabled(QAudioSink is not None and QMediaDevices is not None)
        self._impedance_tab_pitch.toggled.connect(self._set_impedance_audio_enabled)
        self.impedance_read_signal.connect(self._show_drill_impedance)
        self.impedance_monitor_finished_signal.connect(self._finish_impedance_monitor_toggle)
        self.drill_auto_stop_finished_signal.connect(self._finish_drill_auto_stop)
        self.impedance_timer = QTimer(self)
        self.impedance_timer.setTimerType(Qt.TimerType.PreciseTimer)
        self.impedance_timer.timeout.connect(self._poll_drill_impedance)
        self.tabs.currentChanged.connect(lambda _index: self._refresh_impedance_poll_rate())
        if getattr(self.controller, "direct_api", False) and self._impedance_monitoring_enabled:
            self.impedance_timer.start(200)
        self._update_impedance_monitor_controls()
        if getattr(self.controller, "direct_api", False) and getattr(self.controller, "drive", None) is not None:
            QTimer.singleShot(250, self._disable_impedance_hardware_default)
        self.project_session_timer = QTimer(self)
        self.project_session_timer.timeout.connect(self._autosave_project_session)
        self.project_session_timer.start(1000)
        if not getattr(self.controller,"direct_api",False):
            self._start_warning_auto_confirm_watcher()

    def _poll_drill_impedance(self) -> None:
        if not self._impedance_monitoring_enabled:
            return
        drive = getattr(self.controller, "drive", None)
        if drive is not self._impedance_drive:
            self._auto_stop_seen = False
            self._auto_stop_waiting_for_clearance = False
            self._impedance_drive = drive
            self._impedance_failed = False
            self._auto_stop_default_pending = drive is not None
            self._impedance_toggle_requested = False
            self._impedance_mode_error = None
            self._impedance_last_sample = None
            self._impedance_last_sample_time = 0.0
            self.impedance_label.setText("Impedance: --")
            self.impedance_label.setToolTip("Click to switch Monitoring / Stop. Double-click to open the live impedance plot.")
            if self._impedance_tab_plot is not None:
                self._impedance_tab_plot.clear()
                if self._impedance_audio is not None:
                    self._impedance_audio.set_value(None)
                message = "Waiting for a reading…" if drive is not None else "No direct USB connection."
                if self._impedance_tab_status is not None:
                    self._impedance_tab_status.setText(message)
                if self._impedance_popup_status is not None:
                    self._impedance_popup_status.setText(message)
        if (drive is None or self._impedance_pending or self._impedance_failed
                or self._drill_auto_stop_pending or self._auto_stop_recovery_pending):
            if self._impedance_tab_plot is not None:
                self._impedance_tab_plot.update()
            return
        self._impedance_pending = True

        def read() -> None:
            try:
                value = drive.try_read_drill_status()
            except Exception as exc:
                self.impedance_read_signal.emit(drive, None, str(exc))
            else:
                self.impedance_read_signal.emit(drive, value, None)

        threading.Thread(target=read, daemon=True).start()

    def _disable_impedance_hardware_default(self) -> None:
        """Leave live hardware Auto-Stop off until monitoring is explicitly enabled."""
        if self._impedance_monitoring_enabled or self._impedance_monitor_toggle_pending:
            return
        drive = getattr(self.controller, "drive", None)
        if drive is None:
            return

        def worker() -> None:
            try:
                if drive.drill_state():
                    drive.drill_off()
                drive.set_drill_auto_stop(False)
            except Exception as exc:
                self.event_log.write("drill.impedance_default_disable_failed", error=str(exc))
            else:
                self.event_log.write("drill.impedance_default_disabled")

        threading.Thread(target=worker, daemon=True).start()

    def _show_drill_impedance(self, drive, value, error) -> None:
        self._impedance_pending = False
        if not self._impedance_monitoring_enabled:
            return
        if drive is not getattr(self.controller, "drive", None):
            return
        if error is not None:
            self._impedance_failed = True
            self._impedance_toggle_requested = False
            self.impedance_label.setText("Impedance: --")
            self.impedance_label.setToolTip(f"Polling stopped. Click to retry or double-click to open the live plot. {error}")
            self.event_log.write("drill.impedance_read_failed", error=error)
        elif value is not None:
            mode = self._impedance_mode_label(value)
            if not value.auto_stop_enabled:
                self.impedance_label.setText("Impedance: --")
            elif value.impedance_valid:
                self.impedance_label.setText(f"Impedance: {value.raw_impedance}")
            else:
                self.impedance_label.setText(f"Impedance: {mode}")
            tooltip = f"{mode}. Hardware threshold: {value.raw_auto_stop_threshold}. Click to switch Monitoring / Stop."
            if self._impedance_mode_error:
                tooltip += f" {self._impedance_mode_error}"
            self.impedance_label.setToolTip(tooltip)
        self._handle_impedance_plot_sample(value, error)
        if value is None:
            return
        if value.power_code != 2:
            self._auto_stop_seen = False
        elif (value.auto_stop_enabled and value.raw_auto_stop_threshold > 0
              and not self._auto_stop_default_pending):
            self._handle_auto_stop_trigger(drive, value)
        if self._auto_stop_recovery_pending:
            return
        if self._auto_stop_waiting_for_clearance:
            threshold = value.raw_auto_stop_threshold
            if value.power_code != 2 or not value.auto_stop_enabled or threshold <= 0:
                self._auto_stop_waiting_for_clearance = False
            elif (value.impedance_valid and value.raw_impedance > threshold
                  and not self._impedance_toggle_requested
                  and not self._single_hole_auto_stop.is_set()
                  and not self._motion_is_active(include_paused_hole=False)
                  and not getattr(self, "restart_required", False)):
                self._start_auto_stop_reset(drive, threshold)
                return
        if self._impedance_toggle_requested:
            self._impedance_toggle_requested = False
            self._auto_stop_default_pending = False
            if self._require_idle("Drill Auto-Stop"):
                in_stop_mode = value.auto_stop_enabled and value.raw_auto_stop_threshold > 0
                self._set_drill_auto_stop(drive, 0 if in_stop_mode else self.drill_stop_threshold.value(),
                                          automatic=False)
        elif self._auto_stop_default_pending:
            if value.auto_stop_enabled and value.raw_auto_stop_threshold == 0:
                self._auto_stop_default_pending = False
            elif not value.powered and not self._motion_is_active() and not getattr(self, "restart_required", False):
                self._auto_stop_default_pending = False
                self._set_drill_auto_stop(drive, 0, automatic=True)

    def _toggle_drill_impedance(self) -> None:
        if not self._impedance_monitoring_enabled:
            return
        if self._drill_auto_stop_pending or not self._require_idle("Drill Auto-Stop"):
            return
        drive = getattr(self.controller, "drive", None)
        if drive is None:
            QMessageBox.information(self, "Drill Auto-Stop", "Connect to the controller first.")
            return
        if drive is not self._impedance_drive:
            self._poll_drill_impedance()
        self._impedance_failed = False
        self._impedance_toggle_requested = True
        self._poll_drill_impedance()

    def _update_impedance_monitor_controls(self) -> None:
        """Keep every live-view switch synchronized with the polling state."""
        enabled = bool(self._impedance_monitoring_enabled)
        text = "Disable impedance" if enabled else "Enable impedance"
        for button in (
            getattr(self, "_impedance_tab_monitor_btn", None),
            getattr(self, "_impedance_popup_monitor_btn", None),
        ):
            if button is not None:
                button.setText(text)
                button.setEnabled(not self._impedance_monitor_toggle_pending)
        auto_stop = getattr(self, "_impedance_tab_auto_stop", None)
        if auto_stop is not None:
            auto_stop.setEnabled(enabled and not self._impedance_monitor_toggle_pending)
        reset = getattr(self, "_impedance_tab_reset_btn", None)
        if reset is not None:
            reset.setEnabled(enabled and not self._impedance_monitor_toggle_pending)

    def _toggle_impedance_monitoring(self) -> None:
        """Enable/disable all impedance traffic, including hardware Auto-Stop."""
        if self._impedance_monitor_toggle_pending:
            return
        drive = getattr(self.controller, "drive", None)
        if drive is None:
            QMessageBox.information(self, "Impedance monitoring", "Connect to the live controller first.")
            return
        if self._drill_auto_stop_pending or self._auto_stop_recovery_pending:
            self.set_status("Wait for the current Auto-Stop change to finish before changing impedance monitoring.")
            return
        if not self._require_idle("Impedance monitoring"):
            return
        target = not self._impedance_monitoring_enabled
        auto_stop_selected = bool(
            target
            and getattr(self, "_impedance_tab_auto_stop", None) is not None
            and self._impedance_tab_auto_stop.isChecked()
        )
        threshold = self.drill_stop_threshold.value() if auto_stop_selected else 0
        self._impedance_monitor_toggle_pending = True
        self._impedance_monitoring_enabled = target
        # Stop the timer before touching the controller. Any already-running
        # read is ignored by _show_drill_impedance once disabled.
        self.impedance_timer.stop()
        self._impedance_pending = False
        self._impedance_failed = False
        self._impedance_toggle_requested = False
        self._auto_stop_default_pending = False
        self._auto_stop_waiting_for_clearance = False
        self._update_impedance_monitor_controls()
        message = "Enabling impedance monitoring…" if target else "Disabling impedance monitoring…"
        for label in (getattr(self, "_impedance_tab_status", None), getattr(self, "_impedance_popup_status", None)):
            if label is not None:
                label.setText(message)
        self.event_log.write("drill.impedance_monitor_toggle_requested", enabled=target)

        def worker() -> None:
            try:
                # Auto-Stop mode can only be changed with the spindle off.
                if drive.drill_state():
                    drive.drill_off()
                status = drive.set_drill_auto_stop(target, raw_threshold=threshold if target else None)
            except Exception as exc:
                self.impedance_monitor_finished_signal.emit(drive, target, str(exc))
            else:
                self.impedance_monitor_finished_signal.emit(drive, target, status)

        threading.Thread(target=worker, daemon=True).start()

    def _finish_impedance_monitor_toggle(self, drive, target: bool, result) -> None:
        self._impedance_monitor_toggle_pending = False
        if drive is not getattr(self.controller, "drive", None):
            return
        if isinstance(result, str):
            # A failed disable must not silently leave polling off; a failed
            # enable remains disabled so the user can retry explicitly.
            self._impedance_monitoring_enabled = False if target else True
            if self._impedance_monitoring_enabled and getattr(self.controller, "direct_api", False):
                self.impedance_timer.start(200)
            self.event_log.write("drill.impedance_monitor_toggle_failed", enabled=target, error=result)
            self.set_status(f"Impedance monitoring change failed: {result}")
            QMessageBox.warning(self, "Impedance monitoring", result)
            self._update_impedance_monitor_controls()
            return
        self._impedance_monitoring_enabled = bool(target)
        if self._impedance_monitoring_enabled:
            self._impedance_failed = False
            self._impedance_last_sample = None
            self._impedance_last_sample_time = 0.0
            self._refresh_impedance_poll_rate()
            if getattr(self.controller, "direct_api", False):
                self.impedance_timer.start()
            self.set_status("Impedance monitoring enabled.")
            self._poll_drill_impedance()
        else:
            self._update_impedance_audio_value(None)
            if self._impedance_tab_status is not None:
                self._impedance_tab_status.setText("Impedance monitoring disabled; hardware Auto-Stop is off.")
            if self._impedance_popup_status is not None:
                self._impedance_popup_status.setText("Impedance monitoring disabled; hardware Auto-Stop is off.")
            self.impedance_label.setText("Impedance: off")
            self.set_status("Impedance monitoring disabled; hardware Auto-Stop is off.")
        self.event_log.write("drill.impedance_monitor_toggle_finished", enabled=target)
        self._update_impedance_monitor_controls()

    def _sync_impedance_tab_threshold(self, value: int) -> None:
        if hasattr(self, "_impedance_tab_threshold_value"):
            self._impedance_tab_threshold_value.setText(str(int(value)))

    def _set_impedance_threshold_dialog(self) -> None:
        value_text, accepted = QInputDialog.getText(
            self,
            "Set Auto-Stop threshold",
            "Raw impedance threshold (1–65535):",
            QLineEdit.EchoMode.Normal,
            str(self.drill_stop_threshold.value()),
        )
        if not accepted:
            return
        try:
            value = int(value_text.strip())
        except (TypeError, ValueError):
            QMessageBox.warning(self, "Auto-Stop threshold", "Enter a whole number from 1 to 65535.")
            return
        if not 1 <= value <= 65535:
            QMessageBox.warning(self, "Auto-Stop threshold", "Enter a whole number from 1 to 65535.")
            return
        self.drill_stop_threshold.setValue(value)
        self._sync_impedance_tab_threshold(value)
        if getattr(self, "_impedance_tab_auto_stop", None) is not None and self._impedance_tab_auto_stop.isChecked():
            drive = getattr(self.controller, "drive", None)
            if drive is not None and self._require_idle("Drill Auto-Stop"):
                self._set_drill_auto_stop(drive, value, automatic=False)

    def _set_impedance_tab_auto_stop(self, enabled: bool) -> None:
        if self._drill_auto_stop_pending or not self._require_idle("Drill Auto-Stop"):
            if hasattr(self, "_impedance_tab_auto_stop"):
                self._impedance_tab_auto_stop.blockSignals(True)
                self._impedance_tab_auto_stop.setChecked(False)
                self._impedance_tab_auto_stop.blockSignals(False)
            return
        drive = getattr(self.controller, "drive", None)
        if drive is None:
            QMessageBox.information(self, "Drill Auto-Stop", "Connect to the controller first.")
            return
        self._impedance_failed = False
        self._impedance_toggle_requested = False
        self._auto_stop_default_pending = False
        self._set_drill_auto_stop(
            drive,
            self.drill_stop_threshold.value() if enabled else 0,
            automatic=False,
        )

    def _reset_drill_auto_stop(self) -> None:
        """Clear a latched Auto-Stop mode without starting the drill."""
        retry_paused_hole = (
            self._single_hole_auto_stop.is_set()
            and self.single_hole_paused
            and not self.controller.has_active_motion()
            and not (self.single_hole_thread and self.single_hole_thread.is_alive())
        )
        if self._drill_auto_stop_pending or self._auto_stop_recovery_pending:
            return
        if not retry_paused_hole and not self._require_idle("Reset Auto-Stop"):
            return
        drive = getattr(self.controller, "drive", None)
        if drive is None:
            QMessageBox.information(self, "Reset Auto-Stop", "Connect to the controller first.")
            return
        threshold = self.drill_stop_threshold.value() if self._impedance_tab_auto_stop.isChecked() else 0
        self._start_auto_stop_reset(drive, threshold)

    @staticmethod
    def _impedance_mode_label(status) -> str:
        if not status.auto_stop_enabled:
            return "Sampling inactive"
        return "Monitoring" if status.raw_auto_stop_threshold == 0 else "Stop"

    def _set_drill_auto_stop(self, drive, threshold, *, automatic) -> None:
        self._drill_auto_stop_pending = True
        self._impedance_mode_error = None
        self.impedance_label.setText("Impedance: Switching…")
        self._auto_stop_restart_cancelled.clear()

        def worker() -> None:
            try:
                running = not automatic and drive.drill_state()
                if running:
                    drive.drill_off()
                status = drive.set_drill_auto_stop(True, raw_threshold=threshold)
                if running and threshold > 0 and not self._auto_stop_restart_cancelled.is_set():
                    drive.drill_on()
                    status = drive.try_read_drill_status()
            except Exception as exc:
                self.drill_auto_stop_finished_signal.emit(drive, None, str(exc), automatic)
            else:
                self.drill_auto_stop_finished_signal.emit(drive, status, None, automatic)

        threading.Thread(target=worker, daemon=True).start()

    def _finish_drill_auto_stop(self, drive, status, error, automatic) -> None:
        reset = self._auto_stop_recovery_pending
        self._auto_stop_recovery_pending = False
        self._drill_auto_stop_pending = False
        if drive is not getattr(self.controller, "drive", None):
            return
        if automatic and error == "Controller busy":
            # The API rejected lock acquisition before sending a write.
            self._auto_stop_default_pending = True
            return
        if error is not None:
            self.event_log.write("drill.auto_stop_change_failed", error=error)
            self._impedance_mode_error = str(error)
            self.impedance_label.setText("Impedance: --")
            if reset and self._single_hole_auto_stop.is_set():
                self.set_status("Auto-Stop triggered. Reset could not be verified.")
                self._set_single_hole_status(f"Paused. Reset could not be verified: {error}")
                self.single_hole_cancel_btn.setEnabled(True)
            if automatic:
                self.set_status(f"Could not set the default Auto-Stop state: {error}")
            else:
                QMessageBox.warning(self, "Drill Auto-Stop", error)
            self._poll_drill_impedance()
        else:
            self._show_drill_impedance(drive, status, None)
            if reset:
                self.controller.consume_auto_stop_triggered()
                self.controller.cancelled.clear()
                self._auto_stop_waiting_for_clearance = (
                    status.power_code == 2 and status.auto_stop_enabled
                    and status.raw_auto_stop_threshold > 0
                    and (not status.impedance_valid
                         or status.raw_impedance <= status.raw_auto_stop_threshold)
                )
                if self._auto_stop_waiting_for_clearance:
                    self.set_status("Auto-Stop triggered. Waiting for impedance to rise above the threshold.")
                elif status.power_code == 2:
                    self.set_status("Auto-Stop rearmed. Drill off; press Start to continue.")
                else:
                    self.set_status("Auto-Stop reset. Drill off.")
                if self._single_hole_auto_stop.is_set():
                    self.set_status("Auto-Stop triggered.")
                    QTimer.singleShot(0, self._offer_single_hole_auto_stop_actions)

    def _start_auto_stop_reset(self, drive, threshold) -> None:
        self._auto_stop_recovery_pending = True
        self._auto_stop_seen = True
        self._auto_stop_waiting_for_clearance = False
        self._auto_stop_default_pending = False
        self._impedance_failed = False
        self._impedance_mode_error = None
        self._impedance_toggle_requested = False
        with self._keyboard_move_lock:
            self._keyboard_move_queue.clear()
            self._keyboard_move_cancelled = self._keyboard_move_active
            self._keyboard_move_resume_after_cancel = False
        self.set_status("Resetting Auto-Stop. Stopping the drill and motion…")

        def worker() -> None:
            try:
                self.controller.stop()
                drive.drill_off()
                status = drive.reset_drill_auto_stop(threshold)
            except Exception as exc:
                self.drill_auto_stop_finished_signal.emit(drive, None, str(exc), False)
            else:
                self.drill_auto_stop_finished_signal.emit(drive, status, None, False)

        threading.Thread(target=worker, daemon=True).start()

    def open_impedance_plot(self) -> None:
        if self._impedance_plot_dialog is not None:
            self._impedance_plot_dialog.raise_()
            self._impedance_plot_dialog.activateWindow()
            return
        dialog = QDialog(self)
        dialog.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        dialog.setWindowTitle("Live Drill Impedance")
        dialog.resize(760, 420)
        layout = QVBoxLayout(dialog)
        plot = ImpedancePlotWidget(dialog)
        layout.addWidget(plot, 1)
        pitch_feedback = QCheckBox("Pitch feedback")
        pitch_feedback.setToolTip("Lower impedance produces a higher tone.")
        layout.addWidget(pitch_feedback)
        reset_button = QPushButton("Reset Auto-Stop")
        reset_button.setToolTip("Clear a latched Auto-Stop state without turning the drill on.")
        reset_button.clicked.connect(self._reset_drill_auto_stop)
        layout.addWidget(reset_button)
        self._impedance_popup_monitor_btn = QPushButton(
            "Disable impedance" if self._impedance_monitoring_enabled else "Enable impedance"
        )
        self._impedance_popup_monitor_btn.setToolTip(
            "Stop impedance polling and turn hardware Auto-Stop fully off."
        )
        self._impedance_popup_monitor_btn.clicked.connect(self._toggle_impedance_monitoring)
        self._impedance_popup_monitor_btn.setEnabled(not self._impedance_monitor_toggle_pending)
        layout.addWidget(self._impedance_popup_monitor_btn)
        status = QLabel("Starting…")
        layout.addWidget(status)
        self._impedance_plot_dialog = dialog
        self._impedance_popup_plot = plot
        self._impedance_popup_status = status
        self._impedance_popup_pitch = pitch_feedback
        if self._impedance_tab_plot is not None:
            plot.samples = list(self._impedance_tab_plot.samples)
            plot.set_threshold(self._impedance_tab_plot.threshold)
        pitch_feedback.setEnabled(QAudioSink is not None and QMediaDevices is not None)
        pitch_feedback.setChecked(self._impedance_tab_pitch.isChecked())
        pitch_feedback.toggled.connect(self._set_impedance_audio_enabled)
        if getattr(self.controller, "direct_api", False):
            self.impedance_timer.setInterval(100)
        if getattr(self.controller, "drive", None) is None:
            status.setText("No direct USB connection.")

        def closed() -> None:
            if self._impedance_tab_pitch is not None:
                self._impedance_tab_pitch.setChecked(pitch_feedback.isChecked())
            self._impedance_plot_dialog = None
            self._impedance_popup_plot = None
            self._impedance_popup_status = None
            self._impedance_popup_pitch = None
            self._refresh_impedance_poll_rate()
            self._update_impedance_audio_value(None)

        dialog.finished.connect(lambda _result: closed())
        dialog.show()
        self._refresh_impedance_poll_rate()

    def _handle_impedance_plot_sample(self, value, error) -> None:
        sample = None
        if value is None:
            message = f"No sample: {error or 'controller busy'}"
        elif not value.auto_stop_enabled:
            message = "Sampling inactive. Live impedance unavailable."
        elif not value.impedance_valid:
            self._impedance_last_sample = None
            message = f"{self._impedance_mode_label(value)}. Waiting for a valid reading…"
        else:
            sample = value.raw_impedance
            self._impedance_last_sample = sample
            self._impedance_last_sample_time = time.monotonic()
            message = f"{self._impedance_mode_label(value)}. Live value: {sample}"
        if value is not None:
            message += f"  ·  Hardware threshold: {value.raw_auto_stop_threshold}"
            threshold = value.raw_auto_stop_threshold
            if self._impedance_tab_plot is not None:
                self._impedance_tab_plot.set_threshold(threshold)
            if self._impedance_popup_plot is not None:
                self._impedance_popup_plot.set_threshold(threshold)
            self._sync_impedance_tab_threshold(self.drill_stop_threshold.value())
            if hasattr(self, "_impedance_tab_auto_stop"):
                self._impedance_tab_auto_stop.blockSignals(True)
                self._impedance_tab_auto_stop.setChecked(bool(value.auto_stop_enabled and threshold > 0))
                self._impedance_tab_auto_stop.blockSignals(False)
        if self._impedance_mode_error:
            message += f"  ·  {self._impedance_mode_error}"
        if sample is None and self._impedance_last_sample is not None and time.monotonic() - self._impedance_last_sample_time <= 1.0:
            sample = self._impedance_last_sample
        if self._impedance_tab_plot is not None:
            self._impedance_tab_plot.add_sample(sample)
        if self._impedance_popup_plot is not None:
            self._impedance_popup_plot.add_sample(sample)
        if self._impedance_tab_status is not None:
            self._impedance_tab_status.setText(message)
        if self._impedance_popup_status is not None:
            self._impedance_popup_status.setText(message)
        self._update_impedance_audio_value(sample)

    def _handle_auto_stop_trigger(self, drive, status=None) -> None:
        """Stop and recover after hardware Auto-Stop reports power code 02."""
        if self._auto_stop_seen or self._auto_stop_recovery_pending or self._drill_auto_stop_pending:
            return
        self.event_log.write(
            "drill.auto_stop_triggered",
            raw_impedance=status.raw_impedance if status else None,
            raw_threshold=status.raw_auto_stop_threshold if status else None,
        )
        self.drill_stop_requested.set()
        if self.single_hole_thread is not None and self.single_hole_thread.is_alive():
            self._single_hole_auto_stop.set()
            self._single_hole_target_update_pending = False
        self.single_hole_cancel_requested.set()
        self.injection_stop_requested.set()
        self._start_auto_stop_reset(
            drive, status.raw_auto_stop_threshold if status else self.drill_stop_threshold.value()
        )
        self.set_status("Auto-Stop triggered.")

    def _set_impedance_audio_enabled(self, enabled: bool) -> None:
        if self._impedance_tab_pitch is not None and self._impedance_tab_pitch.isChecked() != enabled:
            self._impedance_tab_pitch.blockSignals(True)
            self._impedance_tab_pitch.setChecked(enabled)
            self._impedance_tab_pitch.blockSignals(False)
        if self._impedance_popup_pitch is not None and self._impedance_popup_pitch.isChecked() != enabled:
            self._impedance_popup_pitch.blockSignals(True)
            self._impedance_popup_pitch.setChecked(enabled)
            self._impedance_popup_pitch.blockSignals(False)
        if self._impedance_audio is not None:
            self._impedance_audio.set_enabled(enabled)

    def _update_impedance_audio_value(self, sample) -> None:
        visible = bool(
            (self._impedance_tab is not None and self.tabs.currentWidget() is self._impedance_tab and self.isVisible())
            or (self._impedance_plot_dialog is not None and self._impedance_plot_dialog.isVisible())
        )
        if self._impedance_audio is not None:
            self._impedance_audio.set_value(sample if visible else None)

    def _refresh_impedance_poll_rate(self) -> None:
        if not getattr(self.controller, "direct_api", False):
            return
        tab_active = getattr(self, "tabs", None) is not None and self.tabs.currentWidget() is getattr(self, "_impedance_tab", None)
        popup_active = self._impedance_plot_dialog is not None and self._impedance_plot_dialog.isVisible()
        self.impedance_timer.setInterval(100 if tab_active or popup_active else 200)

    def _start_warning_auto_confirm_watcher(self) -> None:
        def worker() -> None:
            while not self.warning_auto_confirm_stop.is_set():
                try:
                    self.controller.confirm_below_skull_warning(timeout_seconds=0.0)
                    self.controller.confirm_no_actual_movement_dialog(timeout_seconds=0.0)
                except Exception:
                    pass
                self.warning_auto_confirm_stop.wait(0.05)

        threading.Thread(target=worker, daemon=True).start()

    def closeEvent(self, event) -> None:  # noqa: N802
        self.event_log.write("app.close_requested", operation_active=self._motion_is_active())
        if self.drill_recovery_active:
            self.set_status("Drill recovery is running. Close the app after it finishes.")
            event.ignore()
            return
        if self._motion_is_active():
            self.stop_motion()
            try:
                self.controller.wait_until_stopped()
            except Exception as exc:
                QMessageBox.warning(self, "Close", str(exc))
                event.ignore()
                return
            # Keep the process alive until cancelled workers have unwound.
            workers = (self.drill_thread, self.single_hole_thread, self.injection_thread,
                       self._manual_syringe_thread, self.benchmark_thread,
                       getattr(self,"direct_operation_thread",None))
            for worker in workers:
                if worker is not None:
                    worker.join(timeout=0.5)
            if any(worker is not None and worker.is_alive() for worker in workers):
                self.set_status("Stopping operations. Close again once they have finished.")
                event.ignore()
                return
        if self._session_log_dirty or self._session_log_path().exists() or self._project_session_path().exists():
            prompt = QMessageBox(self)
            prompt.setWindowTitle("Surgery session")
            prompt.setText(
                "Do you want to export the current surgery reference before closing?\n\n"
                "Choose Keep session to preserve it for the next launch, or Discard saved session "
                "to remove the current surgery data while keeping app settings."
            )
            export_button = prompt.addButton("Export and finish", QMessageBox.AcceptRole)
            keep_button = prompt.addButton("Keep session", QMessageBox.DestructiveRole)
            discard_button = prompt.addButton("Discard saved session", QMessageBox.DestructiveRole)
            cancel_button = prompt.addButton("Cancel close", QMessageBox.RejectRole)
            prompt.setDefaultButton(keep_button)
            prompt.exec()
            if prompt.clickedButton() is cancel_button:
                event.ignore()
                return
            if prompt.clickedButton() is export_button and not self._export_session_log():
                event.ignore()
                return
            if prompt.clickedButton() is discard_button:
                self._discard_saved_session_data()
        try:
            self.window_geometry = {
                "x": self.x(), "y": self.y(),
                "width": self.width(), "height": self.height(),
            }
            self._save_last_used_configs()
            self._save_general_settings()
            self._autosave_project_session()
        except Exception as exc:
            self.event_log.write("app.close_state_save_failed", error_type=type(exc).__name__, error=str(exc))
        self.warning_auto_confirm_stop.set()
        self.impedance_timer.stop()
        if getattr(self.controller,"direct_api",False):
            try:self.controller.close()
            except Exception as exc:
                self.event_log.write("app.close_failed", error=str(exc))
                QMessageBox.warning(self,"USB shutdown",str(exc)+" Use physical Stop if needed.")
                self.impedance_timer.start(200)
                event.ignore(); return
        self.event_log.write("app.closed")
        super().closeEvent(event)

    def _build_ui(self) -> None:
        root = QWidget()
        self.setCentralWidget(root)
        root.setStyleSheet(
            """
            QWidget {
                background: #eef3ea;
                color: #173122;
                font-family: 'Segoe UI';
                font-size: 11px;
            }
            QGroupBox {
                border: 1px solid #d4ded3;
                border-radius: 7px;
                margin-top: 4px;
                background: rgba(255,255,255,0.92);
                font-weight: 600;
                padding-top: 4px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 8px;
                padding: 0 3px;
            }
            QPushButton {
                border: none;
                border-radius: 6px;
                padding: 1px 6px;
                background: #dceae0;
                min-height: 17px;
            }
            QPushButton:hover {
                background: #cfe3d6;
            }
            QPushButton[variant="primary"] {
                background: #0d8a63;
                color: white;
            }
            QPushButton[variant="danger"] {
                background: #b23a48;
                color: white;
            }
            QPushButton[variant="quick-green"] {
                background: #108a54;
                color: white;
            }
            QPushButton[variant="quick-blue"] {
                background: #1f6fbf;
                color: white;
            }
            QPushButton[variant="quick-yellow"] {
                background: #f1c232;
                color: #2d2600;
            }
            QPushButton:disabled,
            QPushButton[variant="primary"]:disabled,
            QPushButton[variant="danger"]:disabled,
            QPushButton[variant="quick-green"]:disabled,
            QPushButton[variant="quick-blue"]:disabled,
            QPushButton[variant="quick-yellow"]:disabled {
                background: #e3e7e3;
                color: #89928b;
            }
            QLineEdit:disabled,
            QSpinBox:disabled,
            QDoubleSpinBox:disabled,
            QComboBox:disabled,
            QListWidget:disabled,
            QPlainTextEdit:disabled {
                background: #e8ebe8;
                color: #89928b;
            }
            QCheckBox:disabled,
            QGroupBox:disabled {
                color: #89928b;
            }
            QGroupBox:disabled {
                border-color: #d6d9d6;
                background: #e8ebe8;
            }
            QLabel[role="hero"] {
                font-size: 34px;
                font-weight: 700;
            }
            QLabel[role="muted"] {
                color: #5e7064;
            }
            QLabel[role="coord"] {
                background: rgba(255,255,255,0.92);
                border: 1px solid #d4ded3;
                border-radius: 8px;
                font-size: 12px;
                font-weight: 700;
                padding: 2px 8px;
            }
            QLineEdit {
                border: 1px solid #cfdbcf;
                border-radius: 6px;
                padding: 1px 3px;
                background: white;
                min-height: 14px;
            }
            """
        )

        layout = QVBoxLayout(root)
        layout.setContentsMargins(8, 6, 8, 8)
        layout.setSpacing(4)

        self.current_ap_label = PositionReadout("-")
        self.current_ml_label = PositionReadout("-")
        self.current_dv_label = PositionReadout("-")
        self.action_status_label = QLabel("Status: No trajectory yet")
        self.action_status_label.setWordWrap(True)
        self.action_status_label.setMinimumHeight(34)
        self.action_status_label.setStyleSheet(
            "font-size: 22px; font-weight: 800; color: #173122; "
            "background: rgba(255,255,255,0.72); border: 1px solid #d4ded3; "
            "border-radius: 7px; padding: 4px 8px;"
        )
        self.move_speed_label = QLabel()
        self.move_speed_label.setObjectName("stepSizeLabel")
        self.move_speed_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.move_speed_label.setMinimumHeight(42)
        self.move_speed_label.setMinimumWidth(190)
        self.move_speed_label.setToolTip("Keyboard movement step size in millimetres")
        self.impedance_label = ImpedanceReadout()
        self.impedance_label.setMinimumHeight(42)
        self.impedance_label.setToolTip("Click to switch Monitoring / Stop. Double-click to open the live impedance plot.")
        self.impedance_label.singleClicked.connect(self._toggle_drill_impedance)
        self.impedance_label.doubleClicked.connect(self.open_impedance_plot)
        for label in (self.current_ap_label, self.current_ml_label, self.current_dv_label):
            label.setAlignment(Qt.AlignmentFlag.AlignCenter)
            label.setProperty("role", "coord")
            label.setMinimumWidth(82)
            label.setCursor(Qt.CursorShape.PointingHandCursor)
            label.setToolTip("Double-click to move this axis to a position in mm")
        for axis, label in zip(("AP", "ML", "DV"), (self.current_ap_label, self.current_ml_label, self.current_dv_label)):
            label.doubleClicked.connect(lambda a=axis: self.open_axis_position_target(a))

        header_container = QVBoxLayout()
        header_container.setSpacing(3)
        position_layout = QHBoxLayout()
        position_layout.setSpacing(5)
        header_layout = QHBoxLayout()
        header_layout.setSpacing(5)
        set_bregma_btn = QPushButton("Set Bregma")
        set_bregma_btn.clicked.connect(self.set_current_location_to_bregma)
        bregma_btn = QPushButton("Bregma")
        bregma_btn.clicked.connect(self.goto_bregma)
        home_btn = QPushButton("Home")
        home_btn.clicked.connect(self.goto_home)
        work_btn = QPushButton("Work")
        work_btn.clicked.connect(self.goto_work)
        go_to_btn = QPushButton("Go to")
        go_to_btn.clicked.connect(self.open_goto_dialog)
        header_stop_btn = QPushButton("Stop")
        header_stop_btn.setProperty("variant", "danger")
        header_stop_btn.style().unpolish(header_stop_btn)
        header_stop_btn.style().polish(header_stop_btn)
        header_stop_btn.clicked.connect(self.stop_motion)
        drill_toggle_btn = QPushButton("Drill On/Off")
        drill_toggle_btn.clicked.connect(self.activate_stereodrive_drill)
        clear_project_btn = QPushButton("Clear Project")
        clear_project_btn.clicked.connect(self.clear_project)
        set_bregma_local_btn = QPushButton("Set Bregma")
        set_bregma_local_btn.clicked.connect(self.set_local_bregma)
        set_lambda_btn = QPushButton("Set Lambda")
        set_lambda_btn.clicked.connect(self.set_lambda)
        self.set_anchor_btn = QPushButton("Set Anchor 1")
        self.set_anchor_btn.clicked.connect(lambda: self.set_anchor(1))
        self.set_anchor2_btn = QPushButton("Set Anchor 2")
        self.set_anchor2_btn.clicked.connect(lambda: self.set_anchor(2))
        self.set_relative_coordinates_btn = QPushButton("Set Relative Coordinates")
        self.set_relative_coordinates_btn.setToolTip(
            "Advanced recovery: declare the current tool position's Bregma-relative AP/ML/DV "
            "coordinates and replace the GUI Bregma origin."
        )
        self.set_relative_coordinates_btn.clicked.connect(self.set_relative_coordinates)
        self.at_anchor_btn = QPushButton("At Anchor 1")
        self.at_anchor_btn.clicked.connect(lambda: self.at_anchor(1))
        self.at_anchor2_btn = QPushButton("At Anchor 2")
        self.at_anchor2_btn.clicked.connect(lambda: self.at_anchor(2))
        self.axis_mode_btn = QPushButton("Axis")
        self.bregma_mode_btn = QPushButton("Bregma")
        self.axis_mode_btn.clicked.connect(lambda: self.set_coordinate_mode("axis"))
        self.bregma_mode_btn.clicked.connect(lambda: self.set_coordinate_mode("bregma"))
        options_btn = QPushButton("Options")
        options_btn.clicked.connect(self.open_options_dialog)
        usb_setup_btn = QPushButton("USB setup / zero calibration")
        usb_setup_btn.clicked.connect(self.open_direct_usb_setup)
        self.recover_drill_btn = QPushButton("Recover")
        self.recover_drill_btn.setToolTip("Attempt to restore movement state after a drill-only fault.")
        self.recover_drill_btn.setEnabled(bool(getattr(self.controller, "direct_api", False) and self.controller.live))
        self.recover_drill_btn.clicked.connect(self.attempt_drill_state_recovery)
        update_btn = QPushButton("Update")
        update_btn.clicked.connect(self.update_from_github)
        self.overlay_combo = QComboBox()
        self.overlay_combo.addItem("None", None)
        overlay_dir = Path(__file__).resolve().parents[1] / "assets" / "background_images"
        for image_path in sorted(overlay_dir.glob("*.png")):
            self.overlay_combo.addItem(image_path.stem, str(image_path))
        self.overlay_combo.currentIndexChanged.connect(self.select_overlay)
        position_layout.addWidget(header_stop_btn)
        position_layout.addWidget(drill_toggle_btn)
        position_layout.addWidget(clear_project_btn)
        position_layout.addWidget(usb_setup_btn)
        position_layout.addWidget(self.recover_drill_btn)
        position_layout.addWidget(options_btn)
        position_layout.addWidget(update_btn)
        position_layout.addWidget(QLabel("Overlay:"))
        position_layout.addWidget(self.overlay_combo)
        position_layout.addStretch(1)
        # Keep the live coordinates and step control together in the right
        # half of the top bar, where they remain visible during operation.
        position_layout.addWidget(self.axis_mode_btn)
        position_layout.addWidget(self.bregma_mode_btn)
        self._coordinate_axis_labels = []
        for axis, readout in (("AP", self.current_ap_label),
                              ("ML", self.current_ml_label),
                              ("DV", self.current_dv_label)):
            axis_label = QLabel(axis)
            self._coordinate_axis_labels.append(axis_label)
            position_layout.addWidget(axis_label)
            position_layout.addWidget(readout)
        position_layout.addWidget(self.move_speed_label)
        header_layout.addWidget(set_bregma_local_btn)
        header_layout.addWidget(set_lambda_btn)
        header_layout.addWidget(self.set_anchor_btn)
        header_layout.addWidget(self.set_anchor2_btn)
        header_layout.addWidget(self.at_anchor_btn)
        header_layout.addWidget(self.at_anchor2_btn)
        header_layout.addWidget(QLabel("Go to:"))
        header_layout.addWidget(bregma_btn)
        header_layout.addWidget(home_btn)
        header_layout.addWidget(work_btn)
        header_layout.addWidget(go_to_btn)
        header_layout.addWidget(self.set_relative_coordinates_btn)
        header_layout.addStretch(1)
        header_container.addLayout(position_layout)
        header_container.addLayout(header_layout)
        header_container.addWidget(self.action_status_label)
        layout.addLayout(header_container)

        self.tabs = QTabWidget()
        layout.addWidget(self.tabs, 1)

        craniotomy_tab = QWidget()
        content = QHBoxLayout(craniotomy_tab)
        content.setContentsMargins(7, 6, 7, 7)
        content.setSpacing(4)
        self.tabs.addTab(craniotomy_tab, "Craniotomy")

        left_panel = QWidget()
        left_layout = QVBoxLayout(left_panel)
        left_layout.setContentsMargins(0, 0, 0, 0)
        left_layout.setSpacing(4)
        content.addWidget(left_panel, 1)

        self._build_options_dialog()

        setup_box = QGroupBox("Setup")
        self.craniotomy_setup_box = setup_box
        setup_layout = QGridLayout(setup_box)
        setup_layout.setContentsMargins(7, 6, 7, 7)
        setup_layout.setHorizontalSpacing(8)
        setup_layout.setVerticalSpacing(3)
        left_layout.addWidget(setup_box)

        self.mid_ap = self._double_spinbox()
        self.mid_ml = self._double_spinbox()
        self.mid_dv = self._double_spinbox()
        self.diameter = self._double_spinbox(value=3.2, minimum=0.1, maximum=20.0)
        self.seed_count = self._spinbox(value=6, minimum=3, maximum=24)
        self.trajectory_points = self._spinbox(value=60, minimum=12, maximum=360)
        self.cut_offset = self._double_spinbox(value=0.0, minimum=-5.0, maximum=5.0)
        self.drill_depth = self._double_spinbox(value=0.20, minimum=0.0, maximum=5.0)
        self._last_configured_max_depth_mm = float(self.drill_depth.value())
        self.drill_depth.valueChanged.connect(self._on_max_drill_depth_changed)
        self.depth_per_round = self._double_spinbox(value=0.05, minimum=0.001, maximum=5.0)
        self.skull_thickness_mm = self._double_spinbox(value=0.25, minimum=0.001, maximum=5.0)
        self.round_time_seconds = self._double_spinbox(value=60.0, minimum=1.0, maximum=3600.0)
        self.round_time_seconds.setToolTip(
            "Target time for one complete circuit around the craniotomy. "
            "Command and settling overhead can make actual elapsed time longer."
        )
        self.drill_rate_mm_per_s = self._double_spinbox(value=0.01, minimum=0.001, maximum=5.0)
        self.drill_rate_mm_per_s.setToolTip(
            "Depth advance rate for the next drilling round. A changed rate is used when a paused round resumes."
        )
        self.delay_at_depth = self._double_spinbox(value=3.0, minimum=0.0, maximum=3600.0)
        self.delay_at_depth.setToolTip("Seconds to wait after the drill reaches its target depth, before retracting or continuing.")
        self.drilling_mode_combo = QComboBox()
        self.drilling_mode_combo.addItem("Spaced burr holes", "boreholes")
        self.drilling_mode_combo.addItem("Continuous path", "continuous")
        self.drilling_mode_combo.setCurrentIndex(0)
        self.drilling_mode_combo.currentIndexChanged.connect(self._on_drilling_mode_changed)
        self.drilling_mode_combo.setToolTip(
            "Spaced burr-hole mode creates separate holes around the perimeter. Continuous path traces the perimeter."
        )
        self.trajectory_points.setEnabled(False)
        self.hole_spacing_mm = self._double_spinbox(value=0.5, minimum=0.1, maximum=10.0)
        self.hole_spacing_mm.setToolTip("Maximum center-to-center distance along the perimeter between burr holes.")
        self.hole_spacing_mm.setEnabled(False)
        self.hole_spacing_mm.valueChanged.connect(self._on_hole_spacing_changed)
        # Geometry edits invalidate the current drilling pass. A paused pass
        # must not remain resumable against a changed plan.
        for control in (
            self.mid_ap, self.mid_ml, self.diameter, self.trajectory_points,
            self.cut_offset, self.depth_per_round, self.skull_thickness_mm, self.mid_dv,
        ):
            control.valueChanged.connect(self._on_drilling_geometry_changed)
        self.auto_start_rounds = QCheckBox("Auto start next round")
        self.auto_start_rounds.setChecked(True)
        self.drilling_mode_description = QLabel(
            "Spaced burr holes: set all seed surfaces first; each hole's surface is inferred from the interpolated seed profile."
        )
        self.drilling_mode_description.setProperty("role", "muted")
        self.drilling_mode_description.setWordWrap(True)
        self.current_seed_spin = self._spinbox(value=1, minimum=1, maximum=1)
        self.current_seed_spin.valueChanged.connect(self.on_seed_spin_changed)
        self.current_seed_coords = QLabel("Seed: -")
        self.current_seed_coords.setWordWrap(True)
        self.current_seed_coords.setProperty("role", "muted")
        self.craniotomy_save_btn = QPushButton("Save")
        self.craniotomy_save_btn.clicked.connect(self.save_craniotomy_config)
        self.craniotomy_load_btn = QPushButton("Load")
        self.craniotomy_load_btn.clicked.connect(self.load_craniotomy_config)
        self.set_center_btn = QPushButton("Set Center")
        self.set_center_btn.clicked.connect(self.set_craniotomy_center)
        self._freeze_mode_saved_enabled: dict[QWidget, bool] | None = None

        setup_layout.addWidget(QLabel("Mid AP"), 0, 0)
        setup_layout.addWidget(self.mid_ap, 0, 1)
        setup_layout.addWidget(QLabel("Mid ML"), 0, 2)
        setup_layout.addWidget(self.mid_ml, 0, 3)
        config_actions_layout = QHBoxLayout()
        config_actions_layout.setContentsMargins(0, 0, 0, 0)
        config_actions_layout.setSpacing(6)
        config_actions_layout.addWidget(self.set_center_btn)
        config_actions_layout.addWidget(self.craniotomy_load_btn)
        config_actions_layout.addWidget(self.craniotomy_save_btn)
        setup_layout.addLayout(config_actions_layout, 0, 4, 1, 2)

        setup_layout.addWidget(QLabel("Diameter (mm)"), 1, 0)
        setup_layout.addWidget(self.diameter, 1, 1)
        setup_layout.addWidget(QLabel("Seed Points"), 1, 2)
        setup_layout.addWidget(self.seed_count, 1, 3)
        setup_layout.addWidget(QLabel("Trajectory Points"), 1, 4)
        setup_layout.addWidget(self.trajectory_points, 1, 5)

        setup_layout.addWidget(QLabel("Cut Offset DV"), 2, 0)
        setup_layout.addWidget(self.cut_offset, 2, 1)
        setup_layout.addWidget(QLabel("Max Depth (mm)"), 2, 2)
        setup_layout.addWidget(self.drill_depth, 2, 3)
        setup_layout.addWidget(QLabel("Skull Thickness (mm)"), 2, 4)
        setup_layout.addWidget(self.skull_thickness_mm, 2, 5)

        timing_box = QGroupBox("Drilling pattern and timing")
        timing_layout = QGridLayout(timing_box)
        timing_layout.setContentsMargins(7, 5, 7, 5)
        timing_layout.setHorizontalSpacing(8)
        timing_layout.setVerticalSpacing(3)
        timing_layout.addWidget(QLabel("Mode"), 0, 0)
        timing_layout.addWidget(self.drilling_mode_combo, 0, 1)
        timing_layout.addWidget(QLabel("Hole spacing (mm)"), 0, 2)
        timing_layout.addWidget(self.hole_spacing_mm, 0, 3)
        self.round_time_label = QLabel("Time per circuit (s)")
        timing_layout.addWidget(self.round_time_label, 0, 4)
        timing_layout.addWidget(self.round_time_seconds, 0, 5)
        timing_layout.addWidget(QLabel("Drill Rate (mm/s)"), 1, 0)
        timing_layout.addWidget(self.drill_rate_mm_per_s, 1, 1)
        timing_layout.addWidget(QLabel("Delay at Depth (s)"), 1, 2)
        timing_layout.addWidget(self.delay_at_depth, 1, 3)
        timing_layout.addWidget(self.auto_start_rounds, 1, 4, 1, 2)
        timing_layout.addWidget(self.drilling_mode_description, 2, 0, 1, 6)
        setup_layout.addWidget(timing_box, 3, 0, 1, 6)
        setup_layout.addWidget(QLabel("Current Seed"), 4, 0)
        setup_layout.addWidget(self.current_seed_spin, 4, 1)
        setup_layout.addWidget(QLabel("Depth increment / round (mm)"), 4, 2)
        setup_layout.addWidget(self.depth_per_round, 4, 3)
        setup_layout.addWidget(QLabel("Centre DV (mm)"), 4, 4)
        setup_layout.addWidget(self.mid_dv, 4, 5)

        self.generate_seeds_btn = QPushButton("Generate Seeds")
        self.generate_seeds_btn.clicked.connect(self.generate_seeds)
        self.move_seed_btn = QPushButton("Next seed")
        self.move_seed_btn.clicked.connect(self.move_to_current_seed)
        self.capture_surface_btn = QPushButton("Set Surface")
        self.capture_surface_btn.setText("Set Seed Surfaces")
        self.capture_surface_btn.clicked.connect(self.capture_surface)
        self.clear_surfaces_btn = QPushButton("Clear Surface Measurements")
        self.clear_surfaces_btn.clicked.connect(self.clear_surface_measurements)
        self.clear_craniotomy_btn = QPushButton("Clear Craniotomy")
        self.clear_craniotomy_btn.clicked.connect(self.clear_craniotomy)
        self.start_round_btn = QPushButton("Start")
        self.start_round_btn.setProperty("variant", "primary")
        self.start_round_btn.style().unpolish(self.start_round_btn)
        self.start_round_btn.style().polish(self.start_round_btn)
        self.start_round_btn.clicked.connect(self.start_drilling_round)
        self.freeze_draw_btn = QPushButton("Freeze Holes")
        self.freeze_draw_btn.setCheckable(True)
        self.freeze_draw_btn.toggled.connect(self.toggle_freeze_mode)
        self.unfreeze_draw_btn = QPushButton("Unfreeze Holes")
        self.unfreeze_draw_btn.setCheckable(True)
        self.unfreeze_draw_btn.toggled.connect(self.toggle_unfreeze_mode)
        self.clear_freeze_btn = QPushButton("Clear Freeze")
        self.clear_freeze_btn.clicked.connect(self.clear_frozen_points)
        setup_layout.addWidget(self.current_seed_coords, 5, 0, 1, 6)

        button_layout = QGridLayout()
        button_layout.setHorizontalSpacing(6)
        button_layout.setVerticalSpacing(3)
        for column in range(3):
            button_layout.setColumnStretch(column, 1)
        button_layout.addWidget(self.generate_seeds_btn, 0, 0)
        button_layout.addWidget(self.clear_surfaces_btn, 0, 1)
        button_layout.addWidget(self.clear_craniotomy_btn, 0, 2)
        button_layout.addWidget(self.capture_surface_btn, 1, 0)
        button_layout.addWidget(self.move_seed_btn, 1, 1)
        button_layout.addWidget(self.freeze_draw_btn, 2, 0)
        button_layout.addWidget(self.clear_freeze_btn, 2, 1)
        button_layout.addWidget(self.unfreeze_draw_btn, 2, 2)
        button_layout.addWidget(self.start_round_btn, 3, 0, 1, 3)
        setup_layout.addLayout(button_layout, 6, 0, 1, 6)

        views_box = QGroupBox()
        views_layout = QVBoxLayout(views_box)
        views_layout.setContentsMargins(7, 6, 7, 7)
        content.addWidget(views_box, 1)

        self.top_view = ProjectionWidget("ML", "AP")
        self.top_view.freeze_drawn.connect(self.mark_frozen_point)
        self.top_view.unfreeze_drawn.connect(self.unmark_frozen_point)
        self.top_view.borehole_freeze_drawn.connect(self.mark_frozen_point)
        self.top_view.borehole_unfreeze_drawn.connect(self.unmark_frozen_point)
        self.top_view.trajectory_point_selected.connect(self.select_craniotomy_point)
        self.top_view.location_double_clicked.connect(self.move_to_map_location)
        self.top_view.set_navigation_enabled(True)
        self.top_view.setMinimumSize(320, 320)
        self.top_view.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        map_layout = QVBoxLayout()
        map_layout.addWidget(self.top_view, 1)
        self.zoom_mode_combo = QComboBox()
        self.zoom_mode_combo.addItems(["Zoom to craniotomy", "Zoom to mid-range", "Zoom to skull"])
        self.zoom_mode_combo.currentIndexChanged.connect(self.set_zoom_mode)
        map_layout.addWidget(self.zoom_mode_combo)
        views_layout.addLayout(map_layout)
        right_panel = QWidget()
        right_panel_layout = QHBoxLayout(right_panel)
        right_panel_layout.setContentsMargins(0, 0, 0, 0)
        right_panel_layout.setSpacing(10)
        self.depth_legend = DepthLegendWidget()
        self.depth_legend.set_depth_scale(self.skull_thickness_mm.value(), self.current_target_depth_mm)
        right_panel_layout.addWidget(self.depth_legend)
        details_panel = QWidget()
        legend_layout = QVBoxLayout(details_panel)
        legend_layout.setContentsMargins(0, 0, 0, 0)
        legend_layout.setSpacing(3)
        self.round_elapsed_label = QLabel("Circuit elapsed: --:--")
        self.round_percent_label = QLabel("Circuit complete: --%")
        self.current_target_depth_label = QLabel("Current Target Depth: -- mm")
        self.change_target_depth_btn = QPushButton("Set Target Depth")
        self.change_target_depth_btn.clicked.connect(self.change_current_target_depth)
        self.restart_round_btn = QPushButton("Restart Round")
        self.restart_round_btn.clicked.connect(self.restart_drilling_round)
        self.round_elapsed_label.setProperty("role", "muted")
        self.round_percent_label.setProperty("role", "muted")
        self.current_target_depth_label.setProperty("role", "muted")
        legend_layout.addWidget(self.round_elapsed_label)
        legend_layout.addWidget(self.round_percent_label)
        legend_layout.addWidget(self.current_target_depth_label)
        target_actions = QHBoxLayout()
        target_actions.addWidget(self.change_target_depth_btn, 1)
        target_actions.addWidget(self.restart_round_btn, 1)
        legend_layout.addLayout(target_actions)
        surface_box = QGroupBox("Craniotomy Seed Points")
        self.craniotomy_surface_box = surface_box
        surface_layout = QVBoxLayout(surface_box)
        self.craniotomy_points_list = QListWidget()
        # Leave enough room for the action button even when the window is
        # short; the seed list should give up height before controls collide.
        self.craniotomy_points_list.setMinimumHeight(80)
        self.craniotomy_points_list.currentRowChanged.connect(self.select_craniotomy_point)
        self.set_craniotomy_surface_btn = QPushButton("Set Surface")
        self.set_craniotomy_surface_btn.clicked.connect(self.set_selected_craniotomy_surface)
        surface_layout.addWidget(self.set_craniotomy_surface_btn)
        surface_layout.addWidget(self.craniotomy_points_list, 1)
        legend_layout.addWidget(surface_box, 1)
        right_panel_layout.addWidget(details_panel, 1)
        left_layout.addWidget(right_panel, 1)
        self.update_current_target_depth_label()
        self.update_move_speed_label()
        self._build_single_hole_tab()
        self._build_injection_tab()
        default_overlay = "skull_bregma_lambda_reference"
        default_index = self.overlay_combo.findText(default_overlay)
        if default_index >= 0:
            self.overlay_combo.setCurrentIndex(default_index)
        self.refresh_craniotomy_points_list()
        self._on_drilling_mode_changed()

    def _build_single_hole_tab(self) -> None:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(8)
        self.tabs.addTab(tab, "Drill Hole")

        setup = QGroupBox("Single Hole")
        grid = QGridLayout(setup)
        grid.addWidget(QLabel(
            "Place the drill tip at the hole start surface. Start records the current calibrated Axis position; depth advances in DV."
        ), 0, 0, 1, 5)
        self.single_hole_depth_mm = self._double_spinbox(value=0.20, minimum=0.01, maximum=5.0)
        self.single_hole_update_target_btn = QPushButton("Update target")
        self.single_hole_update_target_btn.clicked.connect(self.update_single_hole_target)
        self.single_hole_rate_mm_per_s = self._double_spinbox(
            value=float(self.drill_rate_mm_per_s.value()), minimum=0.001, maximum=5.0
        )
        self.single_hole_clearance_mm = self._double_spinbox(value=2.0, minimum=0.1, maximum=10.0)
        self.single_hole_delay_at_depth = self._double_spinbox(value=3.0, minimum=0.0, maximum=3600.0)
        for field in (
            self.single_hole_depth_mm,
            self.single_hole_rate_mm_per_s,
            self.single_hole_clearance_mm,
            self.single_hole_delay_at_depth,
        ):
            field.setFixedWidth(112)
        grid.addWidget(QLabel("Depth to drill (mm)"), 1, 0)
        grid.addWidget(self.single_hole_depth_mm, 1, 1)
        grid.addWidget(self.single_hole_update_target_btn, 1, 2)
        grid.addWidget(QLabel("Drill rate (mm/s)"), 1, 3)
        grid.addWidget(self.single_hole_rate_mm_per_s, 1, 4)
        grid.addWidget(QLabel("Retract above start (mm)"), 2, 0)
        grid.addWidget(self.single_hole_clearance_mm, 2, 1)
        grid.addWidget(QLabel("Delay at Depth (s)"), 2, 2)
        grid.addWidget(self.single_hole_delay_at_depth, 2, 3)
        self.single_hole_origin_label = QLabel("Start position: not captured")
        self.single_hole_origin_label.setProperty("role", "muted")
        grid.addWidget(self.single_hole_origin_label, 3, 0, 1, 5)
        setup.setMaximumWidth(760)
        layout.addWidget(setup, 0, Qt.AlignmentFlag.AlignHCenter)

        progress_box = QGroupBox("Progress")
        progress_layout = QVBoxLayout(progress_box)
        self.single_hole_status_label = QLabel("Status: Ready. Position tip at the surface.")
        self.single_hole_depth_label = QLabel("Depth: 0.00 mm of 0.20 mm")
        self.single_hole_progress = QProgressBar()
        self.single_hole_progress.setRange(0, 1000)
        self.single_hole_progress.setValue(0)
        progress_layout.addWidget(self.single_hole_status_label)
        progress_layout.addWidget(self.single_hole_depth_label)
        progress_layout.addWidget(self.single_hole_progress)
        progress_box.setMaximumWidth(760)
        layout.addWidget(progress_box, 0, Qt.AlignmentFlag.AlignHCenter)

        actions = QHBoxLayout()
        self.single_hole_start_btn = QPushButton("Start")
        self.single_hole_start_btn.setProperty("variant", "primary")
        self.single_hole_start_btn.clicked.connect(self.start_pause_single_hole)
        self.single_hole_cancel_btn = QPushButton("Cancel")
        self.single_hole_cancel_btn.clicked.connect(self.cancel_single_hole)
        self.single_hole_cancel_btn.setEnabled(False)
        actions.addWidget(self.single_hole_start_btn, 1)
        actions.addWidget(self.single_hole_cancel_btn, 1)
        actions_widget = QWidget()
        actions_widget.setLayout(actions)
        actions_widget.setMaximumWidth(500)
        layout.addWidget(actions_widget, 0, Qt.AlignmentFlag.AlignHCenter)

        # Keep the complete impedance view with the drilling controls.  The
        # readout remains the same clickable widget used by the polling logic;
        # double-clicking it still opens the larger detached plot.
        impedance_box = QGroupBox("Live impedance")
        impedance_layout = QVBoxLayout(impedance_box)
        impedance_layout.setContentsMargins(6, 6, 6, 6)
        impedance_header = QHBoxLayout()
        self.impedance_label.setMinimumWidth(210)
        self.impedance_label.setStyleSheet(
            "font-size: 15px; font-weight: 700; padding: 4px 10px; "
            "background: rgba(255,255,255,0.92); border: 1px solid #d4ded3; "
            "border-radius: 6px;"
        )
        impedance_header.addWidget(self.impedance_label)
        self._impedance_tab_pitch = QCheckBox("Pitch feedback")
        self._impedance_tab_pitch.setToolTip("Lower impedance produces a higher tone.")
        impedance_header.addWidget(self._impedance_tab_pitch)
        impedance_header.addWidget(QLabel("Auto-Stop threshold"))
        self._impedance_tab_threshold_value = QLabel(str(self.drill_stop_threshold.value()))
        self._impedance_tab_threshold_value.setMinimumWidth(55)
        self._impedance_tab_threshold_value.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._impedance_tab_threshold_value.setToolTip("Current configured raw threshold. The device may report a different active value until Auto-Stop is set.")
        impedance_header.addWidget(self._impedance_tab_threshold_value)
        set_threshold_btn = QPushButton("Set")
        set_threshold_btn.clicked.connect(self._set_impedance_threshold_dialog)
        impedance_header.addWidget(set_threshold_btn)
        self._impedance_tab_auto_stop = QCheckBox("Auto-Stop")
        self._impedance_tab_auto_stop.setToolTip("Enable hardware Auto-Stop at the threshold shown above; unchecked uses threshold zero (Monitoring).")
        self._impedance_tab_auto_stop.toggled.connect(self._set_impedance_tab_auto_stop)
        reset_auto_stop_btn = QPushButton("Reset Auto-Stop")
        reset_auto_stop_btn.setToolTip("Clear a latched Auto-Stop state without turning the drill on.")
        reset_auto_stop_btn.clicked.connect(self._reset_drill_auto_stop)
        self._impedance_tab_reset_btn = reset_auto_stop_btn
        impedance_header.addWidget(reset_auto_stop_btn)
        impedance_header.addWidget(self._impedance_tab_auto_stop)
        self._impedance_tab_monitor_btn = QPushButton("Disable impedance")
        self._impedance_tab_monitor_btn.setToolTip(
            "Stop impedance polling and turn hardware Auto-Stop fully off."
        )
        self._impedance_tab_monitor_btn.clicked.connect(self._toggle_impedance_monitoring)
        impedance_header.addWidget(self._impedance_tab_monitor_btn)
        impedance_header.addStretch(1)
        impedance_layout.addLayout(impedance_header)
        self._impedance_tab_plot = ImpedancePlotWidget()
        self._impedance_tab_plot.setMinimumSize(0, 170)
        impedance_layout.addWidget(self._impedance_tab_plot, 1)
        self._impedance_tab_status = QLabel("Starting…")
        self._impedance_tab_status.setProperty("role", "muted")
        impedance_layout.addWidget(self._impedance_tab_status)
        layout.addWidget(impedance_box, 0)
        layout.addStretch(1)
        self._impedance_tab = tab

        self.single_hole_progress_signal.connect(self._update_single_hole_progress)
        self.single_hole_status_signal.connect(self._set_single_hole_status)
        self.single_hole_finished_signal.connect(self._on_single_hole_finished)

    def _build_injection_tab(self) -> None:
        injection_tab = QWidget()
        outer_layout = QHBoxLayout(injection_tab)
        outer_layout.setContentsMargins(7, 6, 7, 7)
        outer_layout.setSpacing(6)
        left_panel = QWidget()
        self.injection_controls_panel = left_panel
        layout = QVBoxLayout(left_panel)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(4)
        outer_layout.addWidget(left_panel, 1)
        self.plunger_gauge = PlungerGaugeWidget()
        self.tabs.addTab(injection_tab, "Injection")

        status_box = QGroupBox("Manual Control")
        self.manual_control_box = status_box
        status_layout = QGridLayout(status_box)
        status_layout.setContentsMargins(7, 6, 7, 7)
        status_layout.setHorizontalSpacing(8)
        status_layout.setVerticalSpacing(3)
        layout.addWidget(status_box)

        self.manual_volume_label = QLabel()
        self.syringe_position_label = QLabel("Syringe position = -- nl")
        self.syringe_position_label.setProperty("role", "muted")
        self.injection_rate_label = QLabel("Current volume rate = -- nl/min")
        self.injection_rate_label.setProperty("role", "muted")
        self.manual_volume_combo = QComboBox()
        for volume in INJECTION_VOLUME_OPTIONS_NL:
            self.manual_volume_combo.addItem(f"{volume} nl", volume)
        self.manual_volume_combo.setCurrentIndex(INJECTION_VOLUME_OPTIONS_NL.index(self.manual_injection_volume_nl))
        self.manual_volume_combo.currentIndexChanged.connect(self.on_manual_volume_combo_changed)
        self.inject_up_btn = QPushButton("Step Syringe Up")
        self.inject_up_btn.clicked.connect(lambda: self.manual_syringe_step(up=True))
        self.inject_down_btn = QPushButton("Step Syringe Down")
        self.inject_down_btn.clicked.connect(lambda: self.manual_syringe_step(up=False))
        self.manual_stop_btn = QPushButton("Stop")
        self.manual_stop_btn.setProperty("variant", "danger")
        self.manual_stop_btn.style().unpolish(self.manual_stop_btn)
        self.manual_stop_btn.style().polish(self.manual_stop_btn)
        self.manual_stop_btn.clicked.connect(self.stop_injection)
        self.empty_syringe_btn = QPushButton("Empty Syringe")
        self.empty_syringe_btn.clicked.connect(self.empty_syringe)
        self.fill_syringe_btn = QPushButton("Fill Syringe")
        self.fill_syringe_btn.clicked.connect(self.fill_syringe)
        self.syringe_goto_target_nl = QSpinBox()
        self.syringe_goto_target_nl.setRange(int(SYRINGE_MIN_NL), int(SYRINGE_MAX_NL))
        self.syringe_goto_target_nl.setSingleStep(10)
        self.syringe_goto_target_nl.setValue(2500)
        self.syringe_goto_btn = QPushButton("Go To")
        self.syringe_goto_btn.clicked.connect(self.goto_syringe_position)
        test_blockage_btn = QPushButton("Test for Blockage")
        test_blockage_btn.clicked.connect(self.test_for_blockage)

        status_layout.addWidget(self.syringe_position_label, 0, 0, 1, 4)
        status_layout.addWidget(QLabel("Current manual injection volume"), 1, 0)
        status_layout.addWidget(self.manual_volume_label, 1, 1, 1, 3)
        status_layout.addWidget(self.injection_rate_label, 2, 0, 1, 4)
        status_layout.addWidget(self.manual_volume_combo, 3, 0, 1, 4)
        status_layout.addWidget(self.inject_up_btn, 4, 0)
        status_layout.addWidget(self.inject_down_btn, 4, 1)
        status_layout.addWidget(self.manual_stop_btn, 4, 2)
        status_layout.addWidget(self.empty_syringe_btn, 4, 3)
        status_layout.addWidget(test_blockage_btn, 5, 0, 1, 4)
        status_layout.addWidget(self.fill_syringe_btn, 6, 3)
        status_layout.addWidget(QLabel("Go to syringe position (nL)"), 7, 0, 1, 2)
        status_layout.addWidget(self.syringe_goto_target_nl, 7, 2)
        status_layout.addWidget(self.syringe_goto_btn, 7, 3)
        status_layout.addWidget(self.plunger_gauge, 0, 4, 8, 1)

        single_box = QGroupBox("Injection")
        self.injection_recipe_box = single_box
        single_layout = QGridLayout(single_box)
        single_layout.setContentsMargins(7, 6, 7, 7)
        single_layout.setHorizontalSpacing(8)
        single_layout.setVerticalSpacing(3)
        layout.addWidget(single_box)

        self.single_injection_volume_nl = self._number_edit(100)
        self.single_injection_volume_nl.editingFinished.connect(self.round_single_injection_volume_up)
        self.insertion_injection_rate_nl_min = self._number_edit(100.0)
        self.main_injection_rate_nl_min = self._number_edit(100.0)
        self.injection_depth_mm = self._number_edit(0.2)
        self.insert_retract_speed_um_s = self._number_edit(20.0)
        self.movement_overshoot_mm = self._number_edit(0.05)
        self.post_inject_pause_s = self._number_edit(5.0)
        self.single_injection_volume_nl.textChanged.connect(self.update_injection_rate_label)
        self.insertion_injection_rate_nl_min.textChanged.connect(self.update_injection_rate_label)
        self.main_injection_rate_nl_min.textChanged.connect(self.update_injection_rate_label)
        self.block_test_volume_nl = self._number_edit(20)
        self.block_test_volume_nl.editingFinished.connect(self.round_test_volume_to_supported)
        for widget in (
            self.single_injection_volume_nl,
            self.insertion_injection_rate_nl_min,
            self.main_injection_rate_nl_min,
            self.injection_depth_mm,
            self.insert_retract_speed_um_s,
            self.movement_overshoot_mm,
            self.post_inject_pause_s,
            self.block_test_volume_nl,
        ):
            widget.textChanged.connect(self.refresh_injection_sequence_summary)
        self.injection_progress = QProgressBar()
        self.injection_progress.setRange(0, 100)
        self.injection_progress.setValue(0)
        self.injection_site_progress = QProgressBar()
        self.injection_site_progress.setRange(0, 100)
        self.injection_site_progress.setValue(0)
        self.start_injection_btn = QPushButton("Start Injection Sequence")
        self.start_injection_btn.setProperty("variant", "primary")
        self.start_injection_btn.style().unpolish(self.start_injection_btn)
        self.start_injection_btn.style().polish(self.start_injection_btn)
        self.start_injection_btn.clicked.connect(self.start_single_injection)
        self.single_site_injection_btn = QPushButton("Single Injection")
        self.single_site_injection_btn.setToolTip(
            "Inject once at the current calibrated position, treating it as the site surface and using the current recipe settings."
        )
        self.single_site_injection_btn.clicked.connect(self.start_injection_at_current_position)
        self.stop_injection_btn = QPushButton("Stop")
        self.stop_injection_btn.setProperty("variant", "danger")
        self.stop_injection_btn.style().unpolish(self.stop_injection_btn)
        self.stop_injection_btn.style().polish(self.stop_injection_btn)
        self.stop_injection_btn.clicked.connect(self.stop_injection)
        self.injection_save_btn = QPushButton("Save Injection Settings")
        self.injection_save_btn.setToolTip("Saves protocol settings only. Injection Sites are not included.")
        self.injection_save_btn.clicked.connect(self.save_injection_config)
        self.injection_load_btn = QPushButton("Load Injection Settings")
        self.injection_load_btn.setToolTip("Loads protocol settings only. Existing Injection Sites are unchanged.")
        self.injection_load_btn.clicked.connect(self.load_injection_config)
        self.sequence_steps_list = QListWidget()
        self.sequence_steps_list.setSpacing(0)
        self.sequence_steps_list.setUniformItemSizes(False)
        self.sequence_steps_list.setWordWrap(True)
        self.sequence_steps_list.setStyleSheet(
            """
            QListWidget {
                font-size: 8pt;
            }
            QListWidget::item {
                margin: 0px;
                padding: 0px 2px;
                min-height: 14px;
            }
            """
        )
        single_layout.addWidget(QLabel("Main injection volume (nl)"), 0, 0)
        single_layout.addWidget(self.single_injection_volume_nl, 0, 1)
        single_layout.addWidget(QLabel("Injection rate (nl/min)"), 0, 2)
        single_layout.addWidget(self.main_injection_rate_nl_min, 0, 3)
        single_layout.addWidget(QLabel("Insertion injection rate (nl/min)"), 0, 4)
        single_layout.addWidget(self.insertion_injection_rate_nl_min, 0, 5)
        single_layout.addWidget(QLabel("Injection depth (mm)"), 1, 0)
        single_layout.addWidget(self.injection_depth_mm, 1, 1)
        single_layout.addWidget(QLabel("Insert/retract speed (um/sec)"), 1, 2)
        single_layout.addWidget(self.insert_retract_speed_um_s, 1, 3)
        single_layout.addWidget(QLabel("Overshoot (mm)"), 1, 4)
        single_layout.addWidget(self.movement_overshoot_mm, 1, 5)
        single_layout.addWidget(QLabel("Post inject pause (s)"), 2, 0)
        single_layout.addWidget(self.post_inject_pause_s, 2, 1)
        single_layout.addWidget(QLabel("Test volume (nl)"), 2, 2)
        single_layout.addWidget(self.block_test_volume_nl, 2, 3)
        single_layout.addWidget(self.injection_load_btn, 2, 4)
        single_layout.addWidget(self.injection_save_btn, 2, 5)
        settings_note = QLabel("Load/save applies to injection settings only; Injection Sites are never changed.")
        settings_note.setProperty("role", "muted")
        single_layout.addWidget(settings_note, 3, 0, 1, 6)
        single_layout.addWidget(QLabel("Program sequence"), 4, 0, 1, 6)
        single_layout.addWidget(self.sequence_steps_list, 5, 0, 1, 6)
        self.injection_progress_label = QLabel("Overall sequence progress")
        single_layout.addWidget(self.injection_progress_label, 6, 0)
        single_layout.addWidget(self.injection_progress, 6, 1, 1, 5)
        self.injection_site_progress_label = QLabel("Current injection/movement")
        single_layout.addWidget(self.injection_site_progress_label, 7, 0)
        single_layout.addWidget(self.injection_site_progress, 7, 1, 1, 5)
        injection_actions_panel = QWidget()
        self.injection_actions_panel = injection_actions_panel
        injection_actions = QHBoxLayout(injection_actions_panel)
        injection_actions.setContentsMargins(0, 0, 0, 0)
        injection_actions.setSpacing(8)
        injection_actions.addWidget(self.start_injection_btn)
        injection_actions.addWidget(self.single_site_injection_btn)
        injection_actions.addWidget(self.stop_injection_btn)
        single_layout.addWidget(injection_actions_panel, 8, 0, 1, 6)
        QTimer.singleShot(0, self._size_injection_action_buttons)

        self._build_injection_sites_section(layout)
        self._build_injection_map(outer_layout)
        self.update_manual_volume_label()
        self.update_injection_rate_label()
        self.refresh_injection_sequence_summary()

    def _build_injection_sites_section(self, parent_layout: QVBoxLayout) -> None:
        """Build the Injection Sites panel below the injection settings."""
        sites_box = QGroupBox("Injection Sites")
        self.injection_sites_box = sites_box
        sites_layout = QGridLayout(sites_box)
        self.injection_sites_layout = sites_layout
        sites_layout.setContentsMargins(7, 6, 7, 7)
        sites_layout.setHorizontalSpacing(8)
        sites_layout.setVerticalSpacing(3)
        parent_layout.addWidget(sites_box, 1)

        self.injection_sites_list = QListWidget()
        self.injection_sites_list.setContextMenuPolicy(Qt.CustomContextMenu)
        self.injection_sites_list.customContextMenuRequested.connect(self.show_injection_site_context_menu)
        add_site_btn = QPushButton("Add Injection Site")
        add_site_btn.clicked.connect(self.add_injection_site)
        add_grid_btn = QPushButton("Add Grid")
        add_grid_btn.clicked.connect(self.add_injection_site_grid)
        remove_site_btn = QPushButton("Remove Selected Site")
        remove_site_btn.clicked.connect(self.remove_selected_injection_site)
        self.validate_sites_btn = QPushButton("Validate Sites")
        self.validate_sites_btn.clicked.connect(self.start_injection_site_validation)
        clear_sites_btn = QPushButton("Clear Sites")
        clear_sites_btn.clicked.connect(self.clear_injection_sites)
        self.save_site_set_btn = QPushButton("Save Site Set")
        self.save_site_set_btn.clicked.connect(self.save_injection_site_set)
        self.load_site_set_btn = QPushButton("Load Site Set")
        self.load_site_set_btn.clicked.connect(self.load_injection_site_set)
        self.nudge_all_sites_btn = QPushButton("Nudge All Sites")
        self.nudge_all_sites_btn.setCheckable(True)
        self.nudge_all_sites_btn.setToolTip(
            "When enabled, AP/ML arrow shortcuts shift every injection site by the current move speed. "
            "The manipulator does not move."
        )
        self.nudge_all_sites_btn.toggled.connect(self.set_nudge_all_sites_active)
        resume_selected_btn = QPushButton("Start From Selected")
        resume_selected_btn.setProperty("variant", "quick-green")
        resume_selected_btn.style().unpolish(resume_selected_btn)
        resume_selected_btn.style().polish(resume_selected_btn)
        resume_selected_btn.clicked.connect(self.resume_injection_from_selected)
        self.injection_site_action_buttons = (
            add_site_btn, add_grid_btn, remove_site_btn,
            self.load_site_set_btn, self.save_site_set_btn, self.nudge_all_sites_btn,
            self.validate_sites_btn, clear_sites_btn, resume_selected_btn,
        )
        for button in self.injection_site_action_buttons:
            button.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.block_check = QCheckBox("Check blockage after each site")
        self.block_check.setChecked(True)
        self.block_check.toggled.connect(self.refresh_injection_sequence_summary)
        self.confirm_insertion_check = QCheckBox("Confirm pipette insertion")
        self.confirm_insertion_check.setChecked(True)
        self.confirm_insertion_check.setToolTip(
            "Pause at the planned insertion depth to confirm the pipette is visibly inserted. "
            "Increase overshoot in 50 µm steps if needed; added travel is reversed before continuing."
        )
        injection_checks = QWidget()
        injection_checks_layout = QHBoxLayout(injection_checks)
        injection_checks_layout.setContentsMargins(0, 0, 0, 0)
        injection_checks_layout.addWidget(self.block_check)
        injection_checks_layout.addWidget(self.confirm_insertion_check)
        injection_checks_layout.addStretch(1)
        sites_layout.addWidget(add_site_btn, 0, 0)
        sites_layout.addWidget(add_grid_btn, 0, 1)
        sites_layout.addWidget(remove_site_btn, 0, 2)
        sites_layout.addWidget(self.load_site_set_btn, 1, 0)
        sites_layout.addWidget(self.save_site_set_btn, 1, 1)
        sites_layout.addWidget(self.nudge_all_sites_btn, 1, 2)
        sites_layout.addWidget(self.validate_sites_btn, 2, 0)
        sites_layout.addWidget(clear_sites_btn, 2, 1)
        sites_layout.addWidget(resume_selected_btn, 2, 2)
        sites_layout.addWidget(injection_checks, 3, 0, 1, 3)
        self.validation_clearance_edit = self._double_spinbox(self.validation_clearance_mm, minimum=0.0, maximum=20.0)
        self.validation_clearance_edit.setToolTip("Validation starts this far above GUI Bregma. Pulsed bench workflows also use this clearance above surfaces and Bregma; complete paths are preflighted.")
        self.validation_clearance_edit.editingFinished.connect(self.save_validation_clearance)
        sites_layout.addWidget(QLabel("Validation / pulsed clearance (mm)"), 4, 0, 1, 2)
        sites_layout.addWidget(self.validation_clearance_edit, 4, 2)
        sites_layout.addWidget(self.injection_sites_list, 5, 0, 1, 3)
        sites_layout.setColumnStretch(0, 1)
        sites_layout.setColumnStretch(1, 1)
        sites_layout.setColumnStretch(2, 1)

    def _size_injection_action_buttons(self) -> None:
        if not hasattr(self, "injection_actions_panel"):
            return
        available = max(0, self.injection_actions_panel.contentsRect().width() - 16)
        width = available // 3
        if width:
            for button in (self.start_injection_btn, self.single_site_injection_btn, self.stop_injection_btn):
                button.setFixedWidth(width)

    def set_injection_sequence_controls_active(self, active: bool) -> None:
        """Lock injection setup while running, preserving progress and emergency controls."""
        if active:
            if self._injection_sequence_saved_enabled is not None:
                return
            saved = {}
            for widget in (self.manual_control_box, self.injection_sites_box, self.injection_map_box):
                saved[widget] = widget.isEnabled()
                widget.setEnabled(False)
            keep_active = {
                self.injection_progress_label,
                self.injection_progress,
                self.injection_site_progress_label,
                self.injection_site_progress,
                self.injection_actions_panel,
                self.start_injection_btn,
                self.stop_injection_btn,
            }
            for widget in self.injection_recipe_box.findChildren(QWidget):
                if widget in keep_active:
                    continue
                saved[widget] = widget.isEnabled()
                widget.setEnabled(False)
            self._injection_sequence_saved_enabled = saved
            return

        if self._injection_sequence_saved_enabled is None:
            return
        for widget, was_enabled in self._injection_sequence_saved_enabled.items():
            widget.setEnabled(was_enabled)
        self._injection_sequence_saved_enabled = None

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        QTimer.singleShot(0, self._size_injection_action_buttons)
        QTimer.singleShot(0, self._fit_coordinate_header)

    def _fit_coordinate_header(self) -> None:
        """Scale the coordinate/step readouts to the available top-bar width."""
        if not hasattr(self, "move_speed_label"):
            return
        available = max(180, self.width() // 2)
        # The step label is the visual anchor; keep it legible while allowing
        # the coordinate readouts to share the right-hand half responsively.
        step_size = max(16, min(30, int(available / 32)))
        readout_font = max(14, min(24, int(available / 40)))
        for readout in (self.current_ap_label, self.current_ml_label, self.current_dv_label):
            font = readout.font()
            font.setPointSize(readout_font)
            font.setBold(True)
            readout.setFont(font)
            # The global coord stylesheet sets a small default; override it
            # here so the live values exactly match the Step/rate display.
            readout.setStyleSheet(
                f"font-size: {step_size}px; font-weight: 900; "
                "background: rgba(255,255,255,0.92); border: 1px solid #d4ded3; "
                "border-radius: 8px; padding: 2px 8px;"
            )
        for axis_label in getattr(self, "_coordinate_axis_labels", []):
            font = axis_label.font()
            font.setPointSize(step_size)
            font.setBold(True)
            axis_label.setFont(font)
        self.move_speed_label.setStyleSheet(
            f"color: {self._step_size_color()}; font-size: {max(16, step_size - 2)}px; font-weight: 800; "
            "padding: 2px 12px; border: 2px solid #315a8a; "
            "border-radius: 8px; background: #eef5ff;"
        )

    def _step_size_color(self) -> str:
        try:
            speed_index = MOVE_SPEED_OPTIONS_MM.index(self.move_speed_step_mm)
        except ValueError:
            speed_index = 0
        ratio = speed_index / max(1, len(MOVE_SPEED_OPTIONS_MM) - 1)
        return f"#{int(37 + ratio * 183):02x}{int(99 - ratio * 61):02x}{int(235 - ratio * 197):02x}"

    def _build_injection_map(self, parent_layout: QHBoxLayout) -> None:
        """Place the injection map in the full-height right-hand column."""
        map_box = QGroupBox("Map")
        self.injection_map_box = map_box
        map_layout = QVBoxLayout(map_box)
        self.injection_sites_view = ProjectionWidget("ML", "AP")
        self.injection_sites_view.location_double_clicked.connect(self.move_to_map_location)
        self.injection_sites_view.location_clicked.connect(self.add_injection_site_from_map)
        self.injection_sites_view.set_navigation_enabled(True)
        self.injection_sites_view.set_coordinate_mode_bregma(self.coordinate_mode == "bregma")
        self.injection_sites_view.set_overlay_image(self.top_view.overlay_image, self.top_view.overlay_calibration)
        self.injection_sites_view.setMinimumSize(320, 320)
        self.injection_sites_view.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        map_layout.addWidget(self.injection_sites_view, 1)
        injection_map_controls = QHBoxLayout()
        self.show_craniotomy_on_injection_map = QCheckBox("Show craniotomy")
        self.show_craniotomy_on_injection_map.setChecked(True)
        self.show_craniotomy_on_injection_map.toggled.connect(lambda _checked: self.redraw_views())
        injection_map_controls.addWidget(self.show_craniotomy_on_injection_map)
        injection_map_controls.addStretch(1)
        self.injection_sites_zoom_combo = QComboBox()
        self.injection_sites_zoom_combo.addItems([
            "Zoom To Craniotomy",
            "Zoom To Injection Map",
            "Zoom To Skull",
        ])
        self.injection_sites_zoom_combo.currentIndexChanged.connect(self.set_injection_sites_zoom_mode)
        injection_map_controls.addWidget(self.injection_sites_zoom_combo)
        map_layout.addLayout(injection_map_controls)
        self.add_sites_on_map_checkbox = QCheckBox("Add sites on map")
        self.add_sites_on_map_checkbox.setToolTip(
            "Click to add unvalidated injection sites without moving the tool. "
            "Drag to pan and use the mouse wheel to zoom. Turn this off to double-click for movement."
        )
        self.add_sites_on_map_checkbox.toggled.connect(self.set_add_sites_on_map)
        map_layout.addWidget(self.add_sites_on_map_checkbox)
        parent_layout.addWidget(map_box, 1)

    def _build_options_dialog(self) -> None:
        self.options_dialog = QDialog(self)
        self.options_dialog.setWindowTitle("Options")
        self.options_dialog.resize(760, 860)
        outer_options_layout = QVBoxLayout(self.options_dialog)
        options_scroll = QScrollArea()
        options_scroll.setWidgetResizable(True)
        options_content = QWidget()
        options_scroll.setWidget(options_content)
        outer_options_layout.addWidget(options_scroll)
        options_layout = QVBoxLayout(options_content)
        direct_label=QLabel("Direct USB: zero calibration required; native StereoDrive must be closed. Optional supervised bench workflows use timed pulses, not continuous speed/flow. Travel limits use mechanical Axis coordinates, not GUI Bregma.")
        direct_label.setWordWrap(True)
        options_layout.addWidget(direct_label)
        impedance_plot_button = QPushButton("Show live impedance plot (10 Hz)")
        impedance_plot_button.setToolTip("Open a live raw drill-impedance plot sampled ten times per second.")
        impedance_plot_button.clicked.connect(self.open_impedance_plot)
        options_layout.addWidget(impedance_plot_button)
        threshold_row = QHBoxLayout()
        threshold_row.addWidget(QLabel("Drill Stop threshold (raw)"))
        self.drill_stop_threshold = QSpinBox()
        self.drill_stop_threshold.setRange(1, 65535)
        self.drill_stop_threshold.setValue(2700)
        self.drill_stop_threshold.setToolTip("Applied when switching to Stop mode. Monitoring requests zero.")
        threshold_row.addWidget(self.drill_stop_threshold)
        threshold_row.addStretch()
        options_layout.addLayout(threshold_row)
        motion_box = QGroupBox("Direct control — speed and travel limits")
        motion_grid = QGridLayout(motion_box)
        self.direct_speed_combo = QComboBox()
        self.direct_speed_combo.addItems(["1", "2"])
        motion_grid.addWidget(QLabel("Axis speed (mm/s; not keyboard step size)"), 0, 0, 1, 2)
        motion_grid.addWidget(self.direct_speed_combo, 0, 2)
        motion_grid.addWidget(QLabel("Minimum"), 1, 1)
        motion_grid.addWidget(QLabel("Maximum"), 1, 2)
        self.direct_limit_edits = {}
        for row, axis in enumerate(("AP", "ML", "DV", "PISTON"), 2):
            unit = "nL" if axis == "PISTON" else "mm"
            pair = []
            for column in (1, 2):
                edit = QDoubleSpinBox()
                edit.setDecimals(3)
                edit.setRange(500 if axis == "PISTON" else -100000, 4500 if axis == "PISTON" else 100000)
                motion_grid.addWidget(edit, row, column)
                pair.append(edit)
            self.direct_limit_edits[axis] = pair
            motion_grid.addWidget(QLabel(f"{axis} ({unit})"), row, 0)
        apply_motion = QPushButton("Apply and save speed / limits")
        apply_motion.clicked.connect(self._apply_direct_motion_options)
        motion_grid.addWidget(apply_motion, 6, 0, 1, 3)
        options_layout.addWidget(motion_box)
        self._sync_direct_motion_options()
        positions_box = QGroupBox("Work — fixed Bregma-relative position (Home is the rail limit)")
        positions_layout = QGridLayout(positions_box)
        self.home_axis_label = QLabel()
        self.work_axis_label = QLabel()
        self.home_axis_label.setText("Fixed mechanical Axis Home: AP 65, ML 5, DV 5 (clamped to rails)")
        self.work_axis_label.setText("Bregma AP 0.000, ML 0.000, DV -10.000 mm")
        self.work_axis_label.setToolTip("Work is fixed at Bregma-relative AP 0, ML 0, DV -10 mm.")
        positions_layout.addWidget(self.work_axis_label, 0, 0, 1, 2)
        self._update_persistent_axis_location_labels()
        options_layout.addWidget(positions_box)
        round_options_box = QGroupBox("Craniotomy sequence")
        round_options_layout = QGridLayout(round_options_box)
        self.drill_round_wait_seconds = self._double_spinbox(
            value=10.0, minimum=0.0, maximum=3600.0
        )
        self.drill_round_wait_seconds.setToolTip(
            "Wait this many seconds after a round completes before automatically starting the next round."
        )
        round_options_layout.addWidget(QLabel("Wait before next round (s)"), 0, 0)
        round_options_layout.addWidget(self.drill_round_wait_seconds, 0, 1)
        self.drill_state_timeout_seconds = self._double_spinbox(
            value=3.0, minimum=1.0, maximum=60.0
        )
        self.drill_state_timeout_seconds.setToolTip(
            "How long to wait for the controller to confirm a drill ON or OFF command."
        )
        round_options_layout.addWidget(QLabel("Drill state confirmation timeout (s)"), 1, 0)
        round_options_layout.addWidget(self.drill_state_timeout_seconds, 1, 1)
        self.drill_state_retries = QSpinBox()
        self.drill_state_retries.setRange(0, 10)
        self.drill_state_retries.setValue(4)
        self.drill_state_retries.setToolTip(
            "Number of times to resend a drill ON or OFF command if its reported state does not match within the timeout."
        )
        round_options_layout.addWidget(QLabel("Drill state retries"), 2, 0)
        round_options_layout.addWidget(self.drill_state_retries, 2, 1)
        options_layout.addWidget(round_options_box)
        options_box = QGroupBox("Keyboard Controls")
        options_grid = QGridLayout(options_box)
        options_grid.addWidget(QLabel("Assign a single key or key combination. Changes save when the app closes."), 0, 0, 1, 2)
        self.movement_key_edits = {}
        key_options = (("speed_decrease", "Decrease movement step"), ("speed_increase", "Increase movement step"), ("ml_left", "ML left"), ("ml_right", "ML right"), ("ap_anterior", "AP anterior"), ("ap_posterior", "AP posterior"), ("dv_up", "DV up"), ("dv_down", "DV down"), ("drill_toggle", "Toggle drill power"), ("volume_down", "Decrease injection volume"), ("volume_up", "Increase injection volume"), ("syringe_up", "Syringe step up"), ("syringe_down", "Syringe step down"), ("stop_injection", "Stop injection"))
        for row, (name, label) in enumerate(key_options, start=1):
            bindings = self.syringe_key_bindings if name in self.syringe_key_bindings else self.movement_key_bindings
            edit = QKeySequenceEdit(QKeySequence(bindings[name]))
            edit.setMaximumSequenceLength(1)
            callback = self._syringe_key_sequence_changed if name in self.syringe_key_bindings else self._movement_key_sequence_changed
            edit.keySequenceChanged.connect(lambda sequence, binding_name=name, handler=callback: handler(binding_name, sequence))
            self.movement_key_edits[name] = edit
            options_grid.addWidget(QLabel(label), row, 0)
            options_grid.addWidget(edit, row, 1)
        reset_keys_btn = QPushButton("Reset keyboard shortcuts")
        reset_keys_btn.clicked.connect(self.reset_movement_key_bindings)
        options_grid.addWidget(reset_keys_btn, len(key_options) + 1, 0, 1, 2)
        options_layout.addWidget(options_box)
        benchmark_box = QGroupBox("Axis Movement Benchmark")
        benchmark_layout = QVBoxLayout(benchmark_box)
        benchmark_layout.addWidget(QLabel(
            "Supervised out-and-back fault test. Configure step sizes in the popup; this does not measure physical displacement."
        ))
        benchmark_btn = QPushButton("Run Movement Fault Test")
        benchmark_btn.clicked.connect(self.start_axis_benchmark)
        benchmark_layout.addWidget(benchmark_btn)
        options_layout.addWidget(benchmark_box)

    def open_options_dialog(self) -> None:
        self.options_dialog.show()
        self.options_dialog.raise_()
        self.options_dialog.activateWindow()

    def attempt_drill_state_recovery(self) -> None:
        if not getattr(self.controller, "direct_api", False) or not self.controller.live:
            QMessageBox.information(self, "Recover", "Recovery is available only for a live USB controller.")
            return
        if not self._require_idle("Recover movement state"):
            return
        state_path = self._app_data_root_dir() / "DirectUSB" / "live" / "api-state.json"
        try:
            from stereodrive_api.controller import Session, StateStore
            saved = StateStore(state_path).read()
            if not saved or saved.get("valid") or not Session._is_drill_only_invalidation(saved):
                QMessageBox.information(
                    self, "Recover movement state",
                    "There is no recoverable drill-only fault in the saved movement state.",
                )
                return
        except Exception as exc:
            QMessageBox.warning(self, "Recover movement state", f"Could not inspect the saved movement state: {exc}")
            return

        prompt = QMessageBox(self)
        prompt.setIcon(QMessageBox.Icon.Warning)
        prompt.setWindowTitle("Recover movement state?")
        prompt.setText(
            "Recovery will issue Stop commands and turn the drill OFF. It will restore movement state only "
            "if the same controller is connected and fresh motor counts match the saved position. "
            "No axis movement will be commanded. Keep the physical Stop accessible. Continue?"
        )
        cancel_button = prompt.addButton("Cancel", QMessageBox.ButtonRole.RejectRole)
        recover_button = prompt.addButton("Recover", QMessageBox.ButtonRole.AcceptRole)
        prompt.setDefaultButton(cancel_button)
        prompt.exec()
        if prompt.clickedButton() is not recover_button:
            return

        self.recover_drill_btn.setEnabled(False)
        self.drill_recovery_active = True
        self.set_status("Checking drill and movement state for recovery.")
        self.event_log.write("drill.recovery_requested", state_path=str(state_path))

        def recover() -> None:
            try:
                from stereodrive_api import Calibration
                calibration_data = self.direct_control_settings.get("calibration")
                if not isinstance(calibration_data, dict):
                    raise RuntimeError("Saved measured USB calibration is unavailable.")
                try:
                    self.controller.close()
                except Exception as close_error:
                    # close() releases the serial handle even when its best-effort
                    # Stop or drill-OFF verification fails. Reconnect performs a
                    # fresh identity/count check and its own verified OFF attempt.
                    if self.controller.drive is not None:
                        raise RuntimeError(f"Could not release the existing USB session: {close_error}") from close_error
                    self.event_log.write("drill.recovery_close_warning", error=str(close_error))
                self.controller.connect(
                    Calibration(**calibration_data), None, state_path,
                    allow_dv=True, allow_piston=True, allow_drill=True,
                    speed=int(self.direct_control_settings.get("speed_mm_s", 1)),
                    allow_pulsed=True,
                    travel_limits=self.direct_control_settings.get("travel_limits"),
                )
                self.event_log.write("drill.recovery_succeeded")
            except Exception as exc:
                self.event_log.write(
                    "drill.recovery_failed", error_type=type(exc).__name__, error=str(exc)
                )
                self.drill_recovery_finished_signal.emit(False, str(exc))
            else:
                self.drill_recovery_finished_signal.emit(
                    True, "Movement state restored. Verify the displayed position before resuming work."
                )

        self.drill_recovery_thread = threading.Thread(target=recover, daemon=True)
        self.drill_recovery_thread.start()

    def _finish_drill_state_recovery(self, succeeded: bool, message: str) -> None:
        self.drill_recovery_active = False
        self.recover_drill_btn.setEnabled(bool(self.controller.live))
        self.set_status(message if succeeded else f"Recovery failed: {message}")
        if succeeded:
            self.refresh_live_position()
            QMessageBox.information(self, "Recovery complete", message)
        else:
            QMessageBox.warning(
                self, "Recovery not completed",
                f"Movement state was not restored. Do not move until the hardware position and calibration have been checked.\n\n{message}",
            )

    def open_direct_usb_setup(self) -> None:
        """Open one live USB calibration surface, independent of planner simulation."""
        if not self._require_idle("USB setup / calibration"):
            return
        # Calibration is a clean hand-off from the planner: discard any
        # pending keyboard axis legs before the exclusive USB jog connection
        # is opened.  The calibration connection itself sends Stop to every
        # axis and resets drill Auto-Stop.
        with self._keyboard_move_lock:
            self._keyboard_move_queue.clear()
            self._keyboard_move_cancelled = False
            self._keyboard_move_current_axis = None
            self._keyboard_move_current_positive = None
        self.event_log.write("usb.calibration_queue_cleared")
        from stereodrive_api import Calibration
        from stereodrive_api.calibration_jog import INITIAL_DIRECTION_MOVE, MIN_CALIBRATION_TRAVEL
        from stereodrive_api.protocol import AXES, BACKLASH, SIGNS
        live_config_root = self._app_data_root_dir() / "DirectUSB" / "live"
        _copy_legacy_user_file(
            Path.home() / "Documents" / "Neurostar_Master" / "Configs" / "DirectUSB" / "live" / "direct-control.json",
            live_config_root / "direct-control.json")
        _copy_legacy_user_file(
            Path.home() / "Documents" / "Neurostar_Master" / "Configs" / "DirectUSB" / "live" / "api-state.json",
            live_config_root / "api-state.json")
        live_profile_path = live_config_root / "direct-control.json"

        was_simulation = not self.controller.live
        if self.controller.drive is not None:
            try:
                self.controller.close()
            except Exception as exc:
                QMessageBox.warning(self, "USB calibration", f"Could not release the current controller: {exc}")
                return

        dialog = QDialog(self)
        dialog.setWindowTitle("USB hardware calibration")
        dialog.resize(900, 760)
        outer = QVBoxLayout(dialog)
        intro = QLabel(
            "Connects directly to the physical USB controller. Use the displayed controller position and last-motion direction, "
            "jog to the physical scale marks, enter those readings, then save. Calibration records the correspondence between "
            "controller counts and physical scale positions. It does not home the device; small initial movements require your confirmation."
        )
        intro.setWordWrap(True)
        outer.addWidget(intro)

        direction_history = QLabel("Movement direction history is not yet initialized")
        direction_history.setObjectName("calibrationDirectionHistoryStatus")
        direction_history.setStyleSheet("color: #b00020; font-weight: bold")
        outer.addWidget(direction_history)

        connection = QLabel("Connecting to hardware…")
        connection.setObjectName("calibrationUsbConnectionStatus")
        outer.addWidget(connection)
        try:
            live_profile = json.loads(live_profile_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            live_profile = {}
        calibration = Calibration(**live_profile["calibration"]) if live_profile.get("calibration") else None
        status_text = QLabel("Waiting for USB position readout…")
        status_text.setObjectName("calibrationCurrentPosition")
        outer.addWidget(status_text)

        scroll = QScrollArea(dialog)
        scroll.setWidgetResizable(True)
        content = QWidget(scroll)
        body = QVBoxLayout(content)
        scroll.setWidget(content)
        outer.addWidget(scroll, 1)

        axis_step = QComboBox(); axis_step.setObjectName("calibrationAxisStep")
        for step in MOVE_SPEED_OPTIONS_MM:
            if step <= 2: axis_step.addItem(f"{step:g}", step)
        axis_step.setCurrentIndex(min(range(axis_step.count()), key=lambda i: abs(float(axis_step.itemData(i))-self.move_speed_step_mm)))
        axis_speed_label = QLabel(f"Move step: {axis_step.currentText()} mm")
        def axis_step_changed(index):
            step = float(axis_step.itemData(index))
            self.move_speed_step_mm = step
            axis_speed_label.setText(f"Move step: {step:g} mm")
            self.update_move_speed_label()
        axis_step.currentIndexChanged.connect(axis_step_changed)
        axis_rate = QComboBox(); axis_rate.setObjectName("calibrationAxisRate")
        axis_rate.addItems(["1", "2"]); axis_rate.setCurrentText(str(live_profile.get("speed_mm_s", 1)))
        piston_step = QComboBox(); piston_step.setObjectName("calibrationPlungerStep")
        piston_step.addItems(["10", "20", "50", "100"])
        step_row = QHBoxLayout()
        step_row.addWidget(QLabel("Axis step (mm)")); step_row.addWidget(axis_step); step_row.addWidget(axis_speed_label)
        step_row.addWidget(QLabel("Axis speed (mm/s)")); step_row.addWidget(axis_rate)
        step_row.addWidget(QLabel("Plunger step (nL)")); step_row.addWidget(piston_step)
        step_row.addStretch(1); body.addLayout(step_row)

        direction_boxes = {}
        position_labels = {}
        input_qualified = dict.fromkeys(AXES, False)
        input_entered = dict.fromkeys(AXES, False)
        jog_buttons = []
        inputs = {}
        for axis in AXES:
            field = QLineEdit(); field.setObjectName("calibratePosition" + axis)
            field.setValidator(QDoubleValidator(-10000, 10000, 3, field) if axis != "PISTON" else QDoubleValidator(0, 5000, 2, field))
            field.setPlaceholderText("Move 200 µm first" if axis != "PISTON" else "Move 50 nL first")
            field.setEnabled(False)
            inputs[axis] = field
            field.textEdited.connect(lambda _text, a=axis: mark_input_entered(a))
        axis_grid = QGridLayout()
        axis_grid.addWidget(QLabel("Axis"), 0, 0)
        axis_grid.addWidget(QLabel("Controller position"), 0, 1)
        axis_grid.addWidget(QLabel("Last movement direction"), 0, 2)
        axis_grid.addWidget(QLabel("Movement"), 0, 3)
        axis_grid.addWidget(QLabel("Physical scale reading"), 0, 5)
        for row, axis in enumerate(AXES, 1):
            axis_grid.addWidget(QLabel(axis + (" (mm)" if axis != "PISTON" else " (nL)")), row, 0)
            pos = QLabel("—"); pos.setObjectName("calibrationPosition" + axis)
            position_labels[axis] = pos
            axis_grid.addWidget(pos, row, 1)
            direction = QComboBox(); direction.setObjectName("calibrationDirection" + axis)
            direction.addItem("Not moved yet", None)
            if axis == "PISTON":
                direction.addItem("Increasing nL", 0 if SIGNS[axis] < 0 else BACKLASH[axis])
                direction.addItem("Decreasing nL", BACKLASH[axis] if SIGNS[axis] < 0 else 0)
            else:
                direction.addItem("Increasing mm", BACKLASH[axis] if SIGNS[axis] > 0 else 0)
                direction.addItem("Decreasing mm", 0 if SIGNS[axis] > 0 else BACKLASH[axis])
            direction.setEnabled(False)
            direction_boxes[axis] = direction; axis_grid.addWidget(direction, row, 2)
            for col, sign in ((3, -1), (4, 1)):
                caption = ("Down" if sign < 0 else "Up") if axis == "PISTON" else ("−" if sign < 0 else "+")
                button = QPushButton(caption); button.setObjectName("calibrationJog" + axis + ("Minus" if sign < 0 else "Plus"))
                button.setEnabled(False)
                button.clicked.connect(lambda _checked=False, a=axis, d=sign: start_jog(a, d))
                axis_grid.addWidget(button, row, col); jog_buttons.append(button)
            axis_grid.addWidget(inputs[axis], row, 5)
        body.addLayout(axis_grid)
        jog_context = {"driver": None, "busy": False, "closing": False, "stopped": False,
                       "resume_sim": was_simulation, "calibration_saved": False}
        stop_button = QPushButton("STOP movement"); stop_button.setObjectName("stopCalibrationJogButton")
        body.addWidget(stop_button)
        message = QLabel("Confirm the small positive-direction initialization moves to begin calibration.")
        message.setWordWrap(True); body.addWidget(message)

        save_button = QPushButton("Save Calibration"); save_button.setObjectName("saveCalibrationButton")
        save_button.setEnabled(False)
        footer = QHBoxLayout(); footer.addStretch(1); footer.addWidget(save_button); outer.addLayout(footer)
        connect_done = threading.Event()
        connection_handled = [False]
        connect_result = {}
        action_done = threading.Event()
        action_result = {}
        stop_done = threading.Event()
        stop_result = {}
        timer = QTimer(dialog); timer.setInterval(50)

        def update_save_enabled():
            save_button.setEnabled(
                jog_context["driver"] is not None and not jog_context["busy"]
                and not jog_context["stopped"]
                and jog_context.get("direction_initialized", False)
                and all(input_qualified[a] and input_entered[a] for a in AXES)
            )

        def mark_input_entered(axis):
            input_entered[axis] = bool(inputs[axis].text().strip())
            update_save_enabled()

        def show_position(snapshot):
            raw = snapshot["raw_counts"]
            states = snapshot.get("backlash_counts") or {}
            travelled = snapshot.get("travelled", {})
            initialized = all(states.get(axis) is not None for axis in AXES)
            jog_context["direction_initialized"] = initialized
            if initialized:
                direction_history.setText("Movement direction history initialized")
                direction_history.setStyleSheet("color: #168038; font-weight: bold")
            else:
                direction_history.setText("Movement direction history is not yet initialized")
                direction_history.setStyleSheet("color: #b00020; font-weight: bold")
            for axis in AXES:
                state = states.get(axis)
                direction_boxes[axis].setCurrentIndex(
                    direction_boxes[axis].findData(state) if state is not None else 0)
                if calibration is not None and state is not None:
                    reference = calibration.reference(dict(AP=5225, ML=5225, DV=5225, PISTON=161.36))
                    if axis == "PISTON":
                        value = 3000 + (raw[axis] - state - reference[axis]) / 161.36
                        position_labels[axis].setText(f"{value:.2f} nL")
                    else:
                        value = SIGNS[axis] * (raw[axis] - state - reference[axis]) / 5225
                        position_labels[axis].setText(f"{value:.3f} mm")
                else:
                    normalized = raw[axis] - (state or 0)
                    position_labels[axis].setText(f"{normalized} counts")
                threshold = MIN_CALIBRATION_TRAVEL[axis]
                input_qualified[axis] = travelled.get(axis, 0) >= threshold - 1e-9
                field = inputs[axis]
                field.setEnabled(input_qualified[axis] and not jog_context["busy"])
                field.setPlaceholderText("Enter physical reading" if input_qualified[axis] else
                                         ("Move 50 nL first" if axis == "PISTON" else "Move at least 200 µm first"))
            status_text.setText("Current controller position. Values show calibrated units when a live calibration is available; otherwise raw counts.")
            can_move = (jog_context["driver"] is not None and not jog_context["busy"]
                        and not jog_context["stopped"] and initialized)
            for button in jog_buttons: button.setEnabled(can_move)
            update_save_enabled()
            pending = [a for a in AXES if not input_qualified[a]]
            if pending:
                axis = pending[0]
                requirement = (f"{MIN_CALIBRATION_TRAVEL[axis]:g} nL" if axis == "PISTON"
                              else f"{MIN_CALIBRATION_TRAVEL[axis] * 1000:g} µm")
                message.setText(f"Move {axis} at least {requirement}; its physical reading field will then unlock.")
            elif not all(input_entered.values()):
                message.setText("Enter the physical scale reading beside each axis, then Save Calibration.")
            else:
                message.setText("All readings are ready. Save Calibration to write the live hardware profile.")

        def start_move(axis, delta):
            driver = jog_context["driver"]
            if driver is None or jog_context["busy"] or not jog_context.get("direction_initialized", False): return
            if abs(delta) < 1e-12:
                message.setText("The entered target is already at the displayed position.")
                return
            try:
                driver.validate_move(axis, delta)
            except Exception as exc:
                QMessageBox.warning(dialog, "Calibration movement", str(exc))
                return
            jog_context["busy"] = True; action_done.clear(); action_result.clear()
            input_entered[axis] = False
            inputs[axis].clear()
            update_save_enabled()
            message.setText("Moving… Stop remains available.")
            for button in jog_buttons: button.setEnabled(False)
            save_button.setEnabled(False)
            def worker():
                try:
                    driver.move(axis, delta, int(axis_rate.currentText()))
                    action_result.update(snapshot=driver.capture_calibration_counts(), text=f"Last movement: {axis} {delta:+g} {'nL' if axis == 'PISTON' else 'mm'}")
                except Exception as exc: action_result["error"] = str(exc)
                finally: action_done.set()
            threading.Thread(target=worker, daemon=True).start()

        def start_jog(axis, direction):
            try:
                delta = direction * float(piston_step.currentText() if axis == "PISTON" else axis_step.currentText())
            except Exception as exc:
                QMessageBox.warning(dialog, "Calibration movement", str(exc)); return
            start_move(axis, delta)

        def initialize_direction_history():
            driver = jog_context["driver"]
            if driver is None or jog_context["busy"] or jog_context["stopped"]: return
            answer = QMessageBox.question(
                dialog, "Initialize movement direction history?",
                "The system will move AP, ML and DV by +0.200 mm (200 µm) each, then eject +50 nL on the plunger. "
                "Confirm that all four movements are safe, the tool is clear, and Stop is accessible.",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if answer != QMessageBox.Yes:
                message.setText("No initialization movement was made. Confirm safety and reopen calibration to try again.")
                return
            jog_context["busy"] = True
            action_done.clear(); action_result.clear()
            message.setText("Initializing direction history with small positive-direction movements…")
            for button in jog_buttons: button.setEnabled(False)
            save_button.setEnabled(False)
            def worker():
                try:
                    for axis in AXES:
                        driver.move(axis, INITIAL_DIRECTION_MOVE[axis], int(axis_rate.currentText()))
                    action_result.update(snapshot=driver.capture_calibration_counts(), initialization=True,
                                         text="Movement direction history initialized.")
                except Exception as exc: action_result.update(error=str(exc), initialization=True)
                finally: action_done.set()
            threading.Thread(target=worker, daemon=True).start()

        def stop_movement():
            driver = jog_context["driver"]
            if driver is None or stop_done.is_set(): return
            stop_button.setEnabled(False); message.setText("Stop requested…")
            def worker():
                try: driver.stop(); stop_result["message"] = "Stop sent. Close calibration, check the device, and reconnect before moving again."
                except Exception as exc: stop_result["error"] = str(exc)
                finally: stop_done.set()
            stop_done.clear(); stop_result.clear()
            threading.Thread(target=worker, daemon=True).start()

        def save_calibration():
            driver = jog_context["driver"]
            if driver is None or not all(input_qualified[a] and input_entered[a] for a in AXES):
                QMessageBox.warning(dialog, "Calibration required", "Move each axis enough to unlock its scale input, enter all four physical readings, then save.")
                return
            try:
                positions = {a: float(inputs[a].text()) for a in ("AP", "ML", "DV")}
                plunger_position = float(inputs["PISTON"].text())
                axis_speed_mm_s = int(axis_rate.currentText())
            except ValueError:
                QMessageBox.warning(dialog, "Calibration required", "Enter a valid number in every physical scale field.")
                return
            if plunger_position < 500:
                QMessageBox.warning(
                    dialog,
                    "Invalid piston position",
                    "Enter the piston position in nL. A value below 500 nL is invalid. "
                    "Move the piston to the middle of its range, 3500 nL (3.5 on the scale), "
                    "then enter 3500.",
                )
                return
            QMessageBox.warning(
                dialog,
                "Piston calibration units",
                "Confirm that the piston position is entered in nL. For example, 3.5 on the "
                "syringe scale must be entered as 3500 nL.",
            )
            jog_context["busy"] = True; action_done.clear(); action_result.clear()
            message.setText("Reading stable idle counters and saving calibration…")
            for field in inputs.values(): field.setEnabled(False)
            for button in jog_buttons: button.setEnabled(False)
            save_button.setEnabled(False)
            def worker():
                try:
                    snapshot = driver.capture_calibration_counts()
                    value = Calibration.from_current_position(
                        snapshot["raw_counts"], positions, plunger_position, snapshot["backlash_counts"])
                    live_config_root.mkdir(parents=True, exist_ok=True)
                    live_profile.update(
                        version=1, live=True,
                        calibration=dict(axis_zero_counts=value.axis_zero_counts,
                                         piston_3000_count=value.piston_3000_count,
                                         anchor_backlash=value.anchor_backlash),
                        speed_mm_s=axis_speed_mm_s,
                        allow_dv=True, allow_piston=True, allow_drill=True, allow_pulsed=True)
                    temporary = live_profile_path.with_suffix(".tmp")
                    with temporary.open("w", encoding="utf-8") as handle:
                        handle.write(json.dumps(live_profile, indent=2, allow_nan=False))
                        handle.flush(); os.fsync(handle.fileno())
                    temporary.replace(live_profile_path)
                    from stereodrive_api.controller import StateStore
                    from stereodrive_api.protocol import SIGNS
                    scales = dict(AP=5225.0, ML=5225.0, DV=5225.0, PISTON=161.36)
                    reference = value.reference(scales)
                    raw_counts = snapshot["raw_counts"]
                    backlash = snapshot["backlash_counts"]
                    normal_counts = {a: raw_counts[a] - backlash[a] for a in AXES}
                    position = {a: (normal_counts[a] - reference[a]) / (SIGNS[a] * scales[a]) for a in AXES}
                    StateStore(live_config_root / "api-state.json").write(dict(
                        version=1, identity=driver.transport.identity, valid=True,
                        utc=time.strftime("%Y-%m-%dT%H:%M:%S%z"), raw=raw_counts,
                        relative_units=position, backlash_state=backlash,
                        absolute_calibration=True, reference_normal=reference,
                        command_normal=normal_counts, scales=scales,
                    ))
                    if self.controller.live:
                        self.direct_control_settings.update(live_profile)
                        self._direct_control_settings_loaded = True
                    action_result.update(calibration=value, path=str(live_profile_path), snapshot=snapshot)
                except Exception as exc: action_result["error"] = str(exc)
                finally: action_done.set()
            threading.Thread(target=worker, daemon=True).start()

        stop_button.clicked.connect(stop_movement)
        save_button.clicked.connect(save_calibration)

        def poll():
            if connect_done.is_set() and not connection_handled[0]:
                connection_handled[0] = True
                if "error" in connect_result:
                    connection.setText("USB connection failed")
                    message.setText(connect_result["error"])
                    return
                driver = connect_result["driver"]
                jog_context["driver"] = driver
                connection.setText("Connected to hardware USB system")
                show_position(driver.capture_calibration_counts())
                QTimer.singleShot(0, initialize_direction_history)
                return
            if stop_done.is_set():
                stop_done.clear(); jog_context["stopped"] = True
                message.setText("STOP FAILED: " + stop_result["error"] + ". Use physical Stop." if "error" in stop_result else stop_result["message"])
                stop_button.setEnabled(True)
                for button in jog_buttons: button.setEnabled(False)
                for field in inputs.values(): field.setEnabled(False)
                save_button.setEnabled(False)
                return
            if not action_done.is_set(): return
            action_done.clear(); jog_context["busy"] = False
            if "error" in action_result:
                message.setText("Hardware action failed: " + action_result["error"])
                stop_button.setEnabled(True)
                if action_result.get("initialization"):
                    direction_history.setText("Movement direction history is not yet initialized")
                    direction_history.setStyleSheet("color: #b00020; font-weight: bold")
                for button in jog_buttons: button.setEnabled(jog_context["driver"] is not None and jog_context.get("direction_initialized", False) and not jog_context["stopped"])
                update_save_enabled()
                return
            if "calibration" in action_result:
                snapshot = action_result["snapshot"]
                show_position(snapshot)
                jog_context["calibration_saved"] = True
                message.setText("Calibration saved. It will load on the next software start.")
                timer.stop()
                dialog.accept()
                return
            snapshot = action_result.get("snapshot")
            if snapshot:
                show_position(snapshot)
                stop_button.setEnabled(True)
                message.setText(action_result.get("text", "Position updated."))
                action_result.clear(); return

        timer.timeout.connect(poll); timer.start()
        def connect_worker():
            try:
                from stereodrive_api.calibration_jog import CalibrationJog
                driver = CalibrationJog(None, simulate=False,
                    journal_path=self._config_root_dir() / ("calibration-jog-" + str(time.time_ns()) + ".json"))
                connect_result["driver"] = driver
            except Exception as exc: connect_result["error"] = str(exc)
            finally: connect_done.set()
        threading.Thread(target=connect_worker, daemon=True).start()
        dialog.reject = lambda: None if not connect_done.is_set() else QDialog.reject(dialog)
        def guard_calibration_close(event):
            if not connect_done.is_set(): event.ignore()
            else: QDialog.closeEvent(dialog, event)
        dialog.closeEvent = guard_calibration_close
        dialog.setProperty("usb_calibration_window", True)

        def cleanup():
            driver = jog_context["driver"]
            if driver is not None:
                try: driver.close()
                except Exception as exc: QMessageBox.warning(self, "USB calibration disconnect", str(exc))
            if jog_context["calibration_saved"]:
                try:
                    self.controller.live = True
                    recovered_calibration = Calibration(**live_profile["calibration"])
                    # A completed USB calibration is an explicit new verified
                    # reference.  Do not depend on the previously invalid
                    # movement journal being restorable: the calibration jog
                    # has just measured fresh counts and direction history.
                    self.controller.connect(
                        recovered_calibration,
                        recovered_calibration.anchor_backlash,
                        live_config_root / "api-state.json",
                        new_reference=True,
                        allow_dv=True, allow_piston=True, allow_drill=True,
                        speed=int(live_profile.get("speed_mm_s", 1)), allow_pulsed=True,
                        travel_limits=live_profile.get("travel_limits"))
                    self.event_log.write(
                        "usb.calibration_reconnected",
                        new_reference=True,
                        recovery_of_invalid_state=True,
                        state_path=str(live_config_root / "api-state.json"),
                    )
                    self.direct_control_settings.update(live_profile)
                    self._direct_control_settings_loaded = True
                    self.setWindowTitle("Neurostar — Direct USB API Planner · LIVE")
                    self.set_status("Live hardware reconnected. The last movement direction is saved after each completed move.")
                    if not self._impedance_monitoring_enabled:
                        QTimer.singleShot(250, self._disable_impedance_hardware_default)
                except Exception as exc:
                    self.controller.live = False
                    try:
                        self.controller.connect_simulation(
                            speed=int(live_profile.get("speed_mm_s", 1)),
                            travel_limits=live_profile.get("travel_limits"))
                    except Exception as simulation_exc:
                        self.set_status(f"Calibration saved; hardware reconnect failed ({exc}); simulation also failed ({simulation_exc}).")
                    else:
                        self.setWindowTitle("Neurostar — Direct USB API Planner · SIMULATION")
                        self.set_status(f"Calibration saved, but hardware reconnect failed. SIMULATION is active; no hardware commands will be sent. {exc}")
                        QMessageBox.warning(self, "Hardware reconnect failed",
                                            "Calibration was saved, but hardware could not be reconnected. The planner is in SIMULATION; no hardware commands will be sent.\n\n" + str(exc))
                return
            if jog_context["resume_sim"] and self.controller.drive is None:
                try:
                    self.controller.connect_simulation(
                        speed=int(self.direct_control_settings.get("speed_mm_s", 1)),
                        travel_limits=self.direct_control_settings.get("travel_limits"))
                except Exception as exc: self.set_status(f"Calibration closed; simulator restart failed: {exc}")

        dialog.finished.connect(lambda _result: (timer.stop(), cleanup()))
        dialog.exec()

    def _motion_is_active(self, *, include_validation_modal: bool = True,
                          include_paused_hole: bool = True) -> bool:
        return bool(
            self.drill_recovery_active
            or self._auto_stop_recovery_pending
            or self._drill_auto_stop_pending
            or
            (self.drill_thread is not None and self.drill_thread.is_alive())
            or (self.single_hole_thread is not None and self.single_hole_thread.is_alive())
            or (include_paused_hole and self.single_hole_paused)
            or (self.injection_thread is not None and self.injection_thread.is_alive())
            or self._manual_syringe_queue_active
            or (self.benchmark_thread is not None and self.benchmark_thread.is_alive())
            or self.validation_move_active
            or (include_validation_modal and self.validation_modal_active)
            or self.controller.has_active_motion()
        )

    def _manual_syringe_queue_is_active(self) -> bool:
        with self._manual_syringe_queue_lock:
            return self._manual_syringe_queue_active

    def _sync_direct_motion_options(self):
        from stereodrive_api.limits import validate_limits
        limits = validate_limits(self.direct_control_settings.get("travel_limits"))
        self.direct_speed_combo.setCurrentText(str(self.direct_control_settings.get("speed_mm_s", 1)))
        for axis, pair in self.direct_limit_edits.items():
            for edit, value in zip(pair, limits[axis]): edit.setValue(value)

    def _apply_direct_motion_options(self):
        if not self._require_idle("Direct control settings"): return
        from stereodrive_api.limits import validate_limits
        try:
            limits = validate_limits({axis: [edit.value() for edit in pair] for axis, pair in self.direct_limit_edits.items()})
            speed = int(self.direct_speed_combo.currentText())
            if self.controller.drive is not None: self.controller.configure_motion(speed, limits)
            self._direct_control_settings_loaded = True
            self.direct_control_settings.update(speed_mm_s=speed, travel_limits=limits)
            self._save_direct_control_settings()
            self.set_status("Direct speed and mechanical Axis / piston limits applied and saved.")
        except Exception as exc:
            QMessageBox.warning(self, "Direct control settings", str(exc))

    def _require_idle(self, title: str = "Movement", *, allow_validation_dialog: bool = False) -> bool:
        if getattr(self,"restart_required",False):
            QMessageBox.information(self,title,"Restart the app after updating before reconnecting or starting another operation.")
            return False
        if self._motion_is_active(include_validation_modal=not allow_validation_dialog):
            QMessageBox.information(self, title, "Finish or stop the current operation first.")
            return False
        return True

    def get_bregma_position(self) -> tuple[float, float, float]:
        return self._axis_to_bregma(self.controller.get_current_axis_position())

    def _require_project_coordinates(self, kind: str) -> None:
        if self.bregma_axis is None:
            raise StereoDriveError("Set GUI Bregma before using project positions.")
        frame = getattr(self, f"{kind}_coordinate_system")
        if frame != "bregma":
            raise StereoDriveError("This older session has ambiguous coordinate references. "
                                   "Recreate the craniotomy, or clear/load a new injection site set before moving.")

    def _axis_clearance_path(self, target: tuple[float, float, float], clearance_dv: float) -> list[tuple[float, float, float]]:
        current = self.controller.get_current_axis_position()
        if all(abs(a - b) <= 0.02 for a, b in zip(current, target)):
            return [target]
        safe_dv = min(current[2], clearance_dv, target[2])
        return [(current[0], current[1], safe_dv), (target[0], target[1], safe_dv), target]

    def _approach_axis_position(self, target: tuple[float, float, float], clearance_dv: float, stop_requested) -> None:
        path=self._axis_clearance_path(target,clearance_dv)
        if getattr(self.controller,"direct_api",False):self.controller.validate_axis_path(path)
        for position in path:
            self.controller.goto_axis_position(*position, delay_seconds=0.5, stop_requested=stop_requested)
            self.controller.wait_for_axis_position(*position, stop_requested=stop_requested)

    def update_from_github(self) -> None:
        if getattr(self.controller,"direct_api",False):
            self._update_direct_branch()
            return
        if not self._require_idle("Update"):
            return
        answer = QMessageBox.warning(
            self,
            "Discard Local Changes?",
            "This will fetch origin/main and discard all local tracked and untracked changes. Continue?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        repo_dir = Path(__file__).resolve().parents[1]
        try:
            subprocess.run(["git", "fetch", "origin"], cwd=repo_dir, check=True, capture_output=True, text=True)
            subprocess.run(["git", "reset", "--hard", "origin/main"], cwd=repo_dir, check=True, capture_output=True, text=True)
            subprocess.run(["git", "clean", "-fd"], cwd=repo_dir, check=True, capture_output=True, text=True)
            restart = QMessageBox.question(
                self,
                "Update Complete",
                "The repository was updated to origin/main. Restart the app now?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.Yes,
            )
            if restart == QMessageBox.Yes:
                QProcess.startDetached(sys.executable, [str(Path(__file__).resolve())])
                self.close()
        except subprocess.CalledProcessError as exc:
            detail = (exc.stderr or exc.stdout or str(exc)).strip()
            QMessageBox.critical(self, "Update Failed", detail)

    def _update_direct_branch(self):
        if not self._require_idle("Update"):return
        if QMessageBox.warning(self,"Update direct-control branch",
                "Stop/disconnect USB and update codex/direct-api-control from origin? Local tracked and non-ignored untracked changes will be put in a recoverable Git stash, then the checkout will match the remote commit. Ignored files and settings outside the repository are preserved. Restart is required before reconnecting USB.",
                QMessageBox.Yes|QMessageBox.No,QMessageBox.No)!=QMessageBox.Yes:return
        try:
            self._save_last_used_configs();self._save_general_settings();self._autosave_project_session()
            self.controller.close();self.refresh_live_position()
            from direct_branch_update import update_checkout
            try:
                result=self._run_direct_operation_with_progress("Update direct-control branch","Checking repository…",
                    lambda cancel,progress:update_checkout(Path(__file__).resolve().parents[1],cancelled=cancel,progress=progress),
                    motor_operation=False)
            finally:self.restart_required=True
            if result is None:
                self.set_status("Update cancelled. USB disconnected; restart before reconnecting. Any backup remains in Git stash.")
                return
            backup=f" Local changes saved in Git stash {result['stash'][:12]}." if result['stash'] else ''
            if QMessageBox.question(self,"Update complete",
                    f"Updated to {result['commit'][:12]}.{backup} Restart now? USB remains disconnected until restart.",
                    QMessageBox.Yes|QMessageBox.No,QMessageBox.Yes)==QMessageBox.Yes:
                self._restart_direct_application()
            else:self.set_status("Update complete. Restart the app before reconnecting USB."+backup)
        except Exception as exc:QMessageBox.warning(self,"Update failed",str(exc)+" USB is disconnected; any saved local changes remain in Git stash.")

    def _restart_direct_application(self):
        if not self.close():return
        lock=getattr(self,"instance_lock",None)
        if lock is not None:lock.unlock()
        arguments=[sys.executable,str(Path(__file__).resolve())]
        if self.controller.live:arguments.append("--live")
        subprocess.Popen(arguments,cwd=Path(__file__).resolve().parents[1])

    def _movement_key_sequence_changed(self, name: str, sequence: QKeySequence) -> None:
        if not sequence.isEmpty():
            self.movement_key_bindings[name] = int(sequence[0].toCombined())

    def _syringe_key_sequence_changed(self, name: str, sequence: QKeySequence) -> None:
        if not sequence.isEmpty():
            self.syringe_key_bindings[name] = int(sequence[0].toCombined())

    def _double_spinbox(self, value: float = 0.0, minimum: float = -100.0, maximum: float = 100.0) -> NumericLineEdit:
        return NumericLineEdit(value=value, minimum=minimum, maximum=maximum)

    def _spinbox(self, value: int, minimum: int, maximum: int) -> NumericLineEdit:
        return NumericLineEdit(value=value, minimum=minimum, maximum=maximum, integer=True)

    def _number_edit(self, value: float | int) -> QLineEdit:
        widget = QLineEdit()
        widget.setText(f"{value:g}")
        widget.setAlignment(Qt.AlignmentFlag.AlignRight)
        return widget

    def _line_float(self, widget: QLineEdit, default: float, minimum: float | None = None, maximum: float | None = None) -> float:
        try:
            value = float(widget.text().strip())
        except ValueError:
            value = default
        if minimum is not None:
            value = max(minimum, value)
        if maximum is not None:
            value = min(maximum, value)
        return value

    def _line_int(self, widget: QLineEdit, default: int, minimum: int | None = None, maximum: int | None = None) -> int:
        value = int(round(self._line_float(widget, float(default), minimum, maximum)))
        return value

    def _set_number_edit(self, widget: QLineEdit, value: float | int) -> None:
        if isinstance(value, int):
            widget.setText(str(value))
        else:
            widget.setText(f"{value:g}")

    def _config_root_dir(self) -> Path:
        root=Path.home() / "Documents" / "Neurostar_Master" / "Configs"
        if getattr(self.controller,"direct_api",False):
            root=root/"DirectUSB"/("live" if self.controller.live else "simulation")
        return root

    def _app_data_root_dir(self) -> Path:
        return _user_app_data_root()

    def _legacy_direct_control_root_dir(self) -> Path:
        return Path.home() / "Documents" / "Neurostar_Master" / "Configs" / "DirectUSB" / (
            "live" if self.controller.live else "simulation")

    def _config_dir(self, kind: str) -> Path:
        mapping = {
            "injection": self._config_root_dir() / "Injection",
            "injection_sites": self._config_root_dir() / "Injection Sites",
            "craniotomy": self._config_root_dir() / "Craniotomy",
        }
        directory = mapping[kind]
        directory.mkdir(parents=True, exist_ok=True)
        return directory

    def _last_used_config_path(self, kind: str) -> Path:
        return self._config_dir(kind) / "last_used.json"

    def _general_settings_path(self) -> Path:
        path = self._app_data_root_dir() / "settings.json"
        _copy_legacy_user_file(self._config_root_dir() / "settings.json", path)
        return path

    def _direct_control_settings_path(self) -> Path:
        path = self._app_data_root_dir() / "DirectUSB" / ("live" if self.controller.live else "simulation") / "direct-control.json"
        _copy_legacy_user_file(self._legacy_direct_control_root_dir() / "direct-control.json", path)
        return path

    def _save_direct_control_settings(self) -> None:
        if not getattr(self.controller,"direct_api",False) or not self._direct_control_settings_loaded:return
        import os
        path=self._direct_control_settings_path()
        path.parent.mkdir(parents=True,exist_ok=True)
        payload=dict(self.direct_control_settings,version=1,live=self.controller.live,
                     axis_zero_reference=self.axis_zero_reference,home_axis=self.home_axis,work_axis=self.work_axis)
        from stereodrive_api.limits import validate_limits
        payload["travel_limits"] = validate_limits(payload.get("travel_limits"))
        payload.setdefault("speed_mm_s", 1)
        # Never store verification, current direction history, or auto-connect intent.
        payload={k:v for k,v in payload.items() if k in ("version","live","calibration","speed_mm_s",
                 "allow_dv","allow_piston","allow_drill","allow_pulsed","travel_limits","axis_zero_reference","home_axis","work_axis")}
        temporary=path.with_suffix(".tmp")
        with temporary.open("w",encoding="utf-8") as handle:
            handle.write(json.dumps(payload,indent=2,allow_nan=False))
            handle.flush();os.fsync(handle.fileno())
        temporary.replace(path)

    def _load_direct_control_settings(self) -> None:
        if not getattr(self.controller,"direct_api",False):return
        self._direct_control_settings_loaded=True
        path=self._direct_control_settings_path()
        if not path.exists():
            # Home/Work and fingerprint were previously stored in settings.json.
            try:self._save_direct_control_settings()
            except OSError as exc:
                self._direct_control_settings_loaded=False
                self.set_status(f"Could not create direct-control settings: {exc}")
            return
        limits_migrated = False
        try:
            from stereodrive_api import Calibration
            from stereodrive_api.limits import PISTON_MAX_NL, PISTON_MIN_NL, validate_limits
            payload=self._read_config_file(path)
            if not isinstance(payload,dict) or payload.get("version")!=1 or type(payload.get("live")) is not bool or payload["live"]!=self.controller.live:
                raise ValueError("Direct settings version/mode mismatch")
            if payload.get("calibration"):
                Calibration(**payload["calibration"]).reference(dict(AP=5225,ML=5225,DV=5225,PISTON=161.36))
            speed=payload.get("speed_mm_s",1)
            stored_limits = payload.get("travel_limits")
            if isinstance(stored_limits, dict) and isinstance(stored_limits.get("PISTON"), (list, tuple)):
                low, high = stored_limits["PISTON"]
                clamped = (max(PISTON_MIN_NL, float(low)), min(PISTON_MAX_NL, float(high)))
                if clamped[0] >= clamped[1]:
                    clamped = (PISTON_MIN_NL, PISTON_MAX_NL)
                if tuple(float(v) for v in (low, high)) != clamped:
                    stored_limits = dict(stored_limits, PISTON=clamped)
                    payload["travel_limits"] = stored_limits
                    limits_migrated = True
            normalized_limits = validate_limits(stored_limits)
            if isinstance(speed,bool) or speed not in (1,2):raise ValueError("Invalid captured speed profile")
            reference=payload.get("axis_zero_reference")
            if reference is not None and (not isinstance(reference,dict) or set(reference)!={"AP","ML","DV"}
                    or any(isinstance(v,bool) or not isinstance(v,(int,float)) or not math.isfinite(v) for v in reference.values())):
                raise ValueError("Invalid saved Axis-zero fingerprint")
            self.direct_control_settings={k:payload[k] for k in ("calibration","speed_mm_s","travel_limits") if k in payload}
            self.direct_control_settings.update(allow_dv=True,allow_piston=True,allow_drill=True,allow_pulsed=True)
            self.direct_control_settings["travel_limits"] = normalized_limits
            self.axis_zero_reference=reference
            self.home_axis=self._session_axis(payload.get("home_axis"))
            self.work_axis=self._session_axis(payload.get("work_axis"))
        except (OSError,ValueError,TypeError,KeyError,json.JSONDecodeError) as exc:
            self._direct_control_settings_loaded=False
            self.direct_control_settings={}
            self.axis_zero_reference=self.home_axis=self.work_axis=None
            self.set_status(f"Direct-control settings ignored: {exc}. Reverify setup before connecting.")
        self._update_persistent_axis_location_labels()
        self._sync_direct_motion_options()
        if limits_migrated and self._direct_control_settings_loaded:
            self._save_direct_control_settings()

    def _project_session_path(self) -> Path:
        return self._config_root_dir() / "project_session.json"

    def _session_log_path(self) -> Path:
        """Return the crash-safe human-readable surgery session journal."""
        return self._app_data_root_dir() / "sessions" / "current-session.txt"

    def _bregma_lambda_metrics(self) -> dict[str, float] | None:
        if self.bregma_axis is None or self.lambda_axis is None:
            return None
        dx, dy, dz = (
            self.lambda_axis[index] - self.bregma_axis[index] for index in range(3)
        )
        horizontal = math.hypot(dx, dy)
        distance = math.sqrt(dx * dx + dy * dy + dz * dz)
        return {
            "distance_mm": distance,
            # Yaw is deviation from the expected posterior AP direction
            # (Bregma -> Lambda, i.e. negative AP), so a square animal with
            # Lambda directly posterior reports approximately 0 degrees.
            "yaw_deg": math.degrees(math.atan2(dy, -dx)) if horizontal or dx else 0.0,
            "pitch_deg": math.degrees(math.atan2(dz, horizontal)) if distance else 0.0,
        }

    @staticmethod
    def _export_mm(value: object) -> str:
        if value is None:
            return "(not set)"
        try:
            number = float(value)
        except (TypeError, ValueError):
            return "(not set)"
        return f"{number:.{EXPORT_MM_DECIMALS}f}"

    @classmethod
    def _export_mm_tuple(cls, value: object) -> str:
        if value is None:
            return "(not set)"
        try:
            values = tuple(value)
        except TypeError:
            return "(not set)"
        if len(values) != 3:
            return "(not set)"
        return "(" + ", ".join(cls._export_mm(item) for item in values) + ")"

    def _write_session_log(self) -> None:
        """Persist current landmarks and geometry without touching export state."""
        path = self._session_log_path()
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            metrics = self._bregma_lambda_metrics()
            lines = [
                "Neurostar surgery session (crash-recovery journal)",
                f"Animal number: {self.animal_number or '(not assigned)'}",
                "",
                f"Bregma Axis AP,ML,DV (mm): {self._export_mm_tuple(self.bregma_axis)}",
                f"Lambda Bregma-relative AP,ML,DV (mm): {self._export_mm_tuple(self.lambda_bregma)}",
                f"Lambda Axis AP,ML,DV (mm): {self._export_mm_tuple(self.lambda_axis)}",
                f"Anchor 1 Bregma-relative AP,ML,DV (mm): {self._export_mm_tuple(self.anchor_bregma)}",
                f"Anchor 2 Bregma-relative AP,ML,DV (mm): {self._export_mm_tuple(self.anchor2_bregma)}",
                "Craniotomy centre Bregma AP,ML,DV (mm): "
                f"({self._export_mm(self.mid_ap.value())}, {self._export_mm(self.mid_ml.value())}, "
                f"{self._export_mm(self.craniotomy_center_dv)})",
            ]
            if metrics:
                lines.extend([
                    "",
                    f"Bregma-Lambda distance (mm): {self._export_mm(metrics['distance_mm'])}",
                    f"Nominal Bregma-Lambda reference used for scaling (mm): {NOMINAL_BREGMA_LAMBDA_MM:.1f}",
                    f"Cranium yaw/orientation relative to posterior AP axis (deg): {metrics['yaw_deg']:.3f}",
                    f"Cranium pitch/tilt (deg): {metrics['pitch_deg']:.3f}",
                ])
            if self.injection_export_records:
                lines.extend(["", "Injection needle coordinates (Bregma frame):"])
                for record in self.injection_export_records:
                    index = record.get("site_number", "?")
                    lines.extend([
                        f"  Site {index}:",
                        "    Needle tip AP,ML (mm): "
                        f"({self._export_mm(record.get('needle_ap_mm'))}, {self._export_mm(record.get('needle_ml_mm'))})",
                        f"    Injection DV (requested depth, mm): {self._export_mm(record.get('injection_dv_mm'))}",
                        f"    Drill-reference surface AP,ML,DV (mm): {self._export_mm_tuple(record.get('surface_bregma'))}",
                        f"    Bregma Axis origin at injection AP,ML,DV (mm): {self._export_mm_tuple(record.get('bregma_axis_at_injection'))}",
                        f"    Requested injection depth (mm): {self._export_mm(record.get('requested_depth_mm'))}",
                        f"    Outcome: {record.get('outcome', 'requested')}",
                    ])
            lines.extend([
                "",
                "This journal is retained until the operator explicitly exports it.",
            ])
            temporary = path.with_suffix(".tmp")
            temporary.write_text("\n".join(lines) + "\n", encoding="utf-8")
            temporary.replace(path)
            self._session_log_dirty = True
        except OSError as exc:
            self.event_log.write("session_log.write_failed", error=str(exc))

    def _export_session_log(self) -> bool:
        path = self._session_log_path()
        # An earlier export intentionally clears the crash-recovery journal.
        # Rebuild it before showing the save dialog, but never offer an empty
        # file for export (which could overwrite a useful prior export).
        try:
            needs_refresh = not path.exists() or path.stat().st_size == 0
        except OSError:
            needs_refresh = True
        if needs_refresh:
            self._write_session_log()
        try:
            if not path.exists() or path.stat().st_size == 0:
                QMessageBox.warning(
                    self,
                    "Export session",
                    "There is no session data available to export yet. "
                    "Set Bregma or record an injection before exporting.",
                )
                return False
        except OSError as exc:
            QMessageBox.warning(self, "Export session", f"Could not read the session journal.\n\n{exc}")
            return False
        default_name = f"neurostar-animal-{self.animal_number or 'unknown'}-session.txt"
        destination, _ = QFileDialog.getSaveFileName(
            self, "Export surgery session", str(Path.home() / default_name), "Text files (*.txt)"
        )
        if not destination:
            return False
        try:
            shutil.copy2(path, destination)
            path.write_text("", encoding="utf-8")
            self._session_log_dirty = False
            self.event_log.write("session_log.exported", destination=destination)
            return True
        except OSError as exc:
            QMessageBox.warning(self, "Export session", f"Could not export the session journal.\n\n{exc}")
            return False

    def _prompt_animal_number(self) -> None:
        value, accepted = QInputDialog.getText(
            self, "New animal", "Animal number (used in the exported session filename):", text=self.animal_number or ""
        )
        if accepted and value.strip():
            self.animal_number = value.strip()
            self._save_general_settings()
            self._write_session_log()

    def _has_recoverable_project_state(self) -> bool:
        return bool(self.seeds or self.trajectory or self.injection_sites or self.quick_locations or self.named_locations)

    def _project_session_dict(self) -> dict[str, object]:
        return {
            "format": "neurostar-project-session-v2",
            "craniotomy_coordinate_system": self.craniotomy_coordinate_system,
            "injection_sites_coordinate_system": self.injection_sites_coordinate_system,
            "coordinate_mode": self.coordinate_mode,
            "bregma_axis": self.bregma_axis,
            "bregma_yaw_deg": self.bregma_yaw_deg,
            "anchor_bregma": self.anchor_bregma,
            "anchor2_bregma": self.anchor2_bregma,
            "anchor_reference_axis": self.anchor_reference_axis,
            "anchor2_reference_axis": self.anchor2_reference_axis,
            "lambda_axis": self.lambda_axis,
            "lambda_bregma": self.lambda_bregma,
            "animal_number": self.animal_number,
            "craniotomy_config": {
                "diameter_mm": self._craniotomy_config().diameter_mm,
                "seed_count": self._craniotomy_config().seed_count,
                "trajectory_points": self._craniotomy_config().trajectory_points,
                "cut_offset_dv_mm": self._craniotomy_config().cut_offset_dv_mm,
                "max_depth_mm": self._craniotomy_config().max_depth_mm,
                "depth_per_round_mm": self._craniotomy_config().depth_per_round_mm,
                "skull_thickness_mm": self._craniotomy_config().skull_thickness_mm,
                "round_time_seconds": self._craniotomy_config().round_time_seconds,
                "drill_rate_mm_per_s": self._craniotomy_config().drill_rate_mm_per_s,
                "auto_start_rounds": self._craniotomy_config().auto_start_rounds,
                "drilling_mode": self._craniotomy_config().drilling_mode,
                "hole_spacing_mm": self._craniotomy_config().hole_spacing_mm,
                "delayAtDepth": self._craniotomy_config().delay_at_depth_seconds,
            },
            "craniotomy_center": {"ap": self.mid_ap.value(), "ml": self.mid_ml.value(), "dv": self.craniotomy_center_dv},
            "seeds": [
                {
                    "index": seed.index, "angle_deg": seed.angle_deg, "ap": seed.ap, "ml": seed.ml,
                    "dv": seed.dv, "sampled_ap": seed.sampled_ap, "sampled_ml": seed.sampled_ml,
                }
                for seed in self.seeds
            ],
            "trajectory": self.trajectory,
            "craniotomy_surface_validated": self.craniotomy_surface_validated,
            "drilled_depths": self.drilled_depths,
            "frozen_points": self.frozen_points,
            "borehole_signature": self.borehole_signature,
            "borehole_depths": self.borehole_depths,
            "frozen_boreholes": self.frozen_boreholes,
            "current_seed_index": self.current_seed_index,
            "current_target_depth_mm": self.current_target_depth_mm,
            "injection_config": self._injection_config_dict(),
            "injection_sites": [
                {"ap": site.ap, "ml": site.ml, "dv": site.dv, "generated": site.generated}
                for site in self.injection_sites
            ],
            "injection_export_records": self.injection_export_records,
            "quick_locations": {
                name: {"ap": location.ap, "ml": location.ml, "dv": location.dv, "coordinate_system": location.coordinate_system}
                for name, location in self.quick_locations.items()
            },
            "named_locations": {
                name: {"ap": location.ap, "ml": location.ml, "dv": location.dv}
                for name, location in self.named_locations.items()
            },
            "overlay_name": Path(str(self.overlay_combo.currentData())).name if self.overlay_combo.currentData() else None,
            "top_zoom_index": self.zoom_mode_combo.currentIndex(),
            "injection_zoom_index": self.injection_sites_zoom_combo.currentIndex(),
            "active_tab": self.tabs.currentIndex(),
        }

    def _autosave_project_session(self) -> None:
        path = self._project_session_path()
        try:
            if not self._has_recoverable_project_state():
                if path.exists():
                    path.unlink()
                return
            path.parent.mkdir(parents=True, exist_ok=True)
            temporary_path = path.with_suffix(".tmp")
            temporary_path.write_text(json.dumps(self._project_session_dict(), indent=2), encoding="utf-8")
            temporary_path.replace(path)
        except Exception:
            # A session backup must never interrupt a live procedure or UI action.
            pass

    @staticmethod
    def _session_axis(value: object) -> tuple[float, float, float] | None:
        if not isinstance(value, list) or len(value) != 3:
            return None
        try:
            position = tuple(float(item) for item in value)
            return position if all(math.isfinite(item) for item in position) else None
        except (TypeError, ValueError):
            return None

    def _sync_anchor_axis_from_bregma(self) -> None:
        """Derive the transient Axis anchor from the saved Bregma-relative location."""
        if self.bregma_axis is None or self.anchor_bregma is None:
            self.anchor_axis = None
        else:
            self.anchor_axis = tuple(
                self.bregma_axis[index] + self.anchor_bregma[index] for index in range(3)
            )
        if self.bregma_axis is None or self.anchor2_bregma is None:
            self.anchor2_axis = None
        else:
            self.anchor2_axis = tuple(
                self.bregma_axis[index] + self.anchor2_bregma[index] for index in range(3)
            )

    def _apply_two_anchor_registration(self) -> None:
        """Update planar yaw and Bregma translation from two reacquired anchors."""
        if not (self.anchor_bregma and self.anchor2_bregma and
                self.anchor_reference_axis and self.anchor2_reference_axis):
            return
        p1, p2 = self.anchor_bregma, self.anchor2_bregma
        q1, q2 = self.anchor_reference_axis, self.anchor2_reference_axis
        px, py = p2[0] - p1[0], p2[1] - p1[1]
        qx, qy = q2[0] - q1[0], q2[1] - q1[1]
        if math.hypot(px, py) < 1e-6 or math.hypot(qx, qy) < 1e-6:
            return
        self.bregma_yaw_deg = math.degrees(math.atan2(px * qy - py * qx, px * qx + py * qy))
        theta = math.radians(self.bregma_yaw_deg)
        rp1 = (p1[0] * math.cos(theta) - p1[1] * math.sin(theta),
               p1[0] * math.sin(theta) + p1[1] * math.cos(theta))
        self.bregma_axis = (q1[0] - rp1[0], q1[1] - rp1[1], q1[2] - p1[2])

    def _offer_project_session_restore(self) -> None:
        path = self._project_session_path()
        if not path.exists():
            return
        try:
            payload = self._read_config_file(path)
            if not isinstance(payload, dict) or not payload.get("format", "").startswith("neurostar-project-session-"):
                raise ValueError("not a project session")
        except (OSError, ValueError, TypeError, json.JSONDecodeError):
            return
        response = QMessageBox.question(
            self,
            "Restore Previous Project?",
            "Restore the previous craniotomy/injection project session?\n\n"
            "Active movements, drilling, and injections are never resumed automatically.",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.Yes,
        )
        if response != QMessageBox.Yes:
            try:
                path.unlink()
            except OSError:
                pass
            return
        try:
            self._restore_project_session(payload)
            self.set_status("Restored the previous project session.")
        except Exception as exc:
            QMessageBox.warning(self, "Restore Previous Project", f"Could not restore the saved project. {exc}")

    def _offer_clear_saved_bregma(self) -> None:
        """Let the user discard a Bregma calibration loaded for this session."""
        if self.bregma_axis is None:
            self.coordinate_mode = "axis"
            self.top_view.set_coordinate_mode_bregma(False)
            self.injection_sites_view.set_coordinate_mode_bregma(False)
            self.update_coordinate_mode_buttons()
            # A cleared Bregma is how the planner starts a new animal.  Older
            # versions did not persist an explicit session marker, so named
            # locations or a prior journal are useful evidence that this is
            # not a first-ever launch.  Do not interrupt a pristine install.
            prior_session = bool(
                self.animal_number
                or self.named_locations
                or self._session_log_path().exists()
                or self._project_session_path().exists()
            )
            if prior_session:
                response = QMessageBox.question(
                    self,
                    "Start new animal?",
                    "No saved Bregma calibration is active. Start a new animal session and enter its animal number?",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.Yes,
                )
                if response == QMessageBox.Yes:
                    self._prompt_animal_number()
            return
        prompt = QMessageBox(self)
        prompt.setWindowTitle("Saved Bregma")
        prompt.setText(
            "A saved GUI Bregma calibration is available. Keep it for this session, or clear it?\n\n"
            "Clearing Bregma also clears its anchor."
        )
        clear_button = prompt.addButton("Clear", QMessageBox.AcceptRole)
        keep_button = prompt.addButton("Keep", QMessageBox.RejectRole)
        prompt.setDefaultButton(keep_button)
        prompt.setEscapeButton(keep_button)
        prompt.exec()
        if prompt.clickedButton() is not clear_button:
            self.update_coordinate_mode_buttons()
            return
        had_session_journal = self._session_log_dirty or self._session_log_path().exists()
        if had_session_journal:
            export_response = QMessageBox.question(
                self,
                "Export previous animal session?",
                "You are starting a new animal. Export the current Bregma/Lambda/Anchor session before clearing it?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.Yes,
            )
            if export_response == QMessageBox.Yes and not self._export_session_log():
                self.update_coordinate_mode_buttons()
                return
        self.bregma_axis = None
        self.bregma_yaw_deg = 0.0
        self.anchor_axis = None
        self.anchor_bregma = None
        self.anchor2_axis = None
        self.anchor2_bregma = None
        self.anchor_reference_axis = None
        self.anchor2_reference_axis = None
        self.lambda_axis = None
        self.lambda_bregma = None
        self.animal_number = None
        self.injection_export_records = []
        self.coordinate_mode = "axis"
        self.update_coordinate_mode_buttons()
        self.top_view.set_coordinate_mode_bregma(False)
        self.injection_sites_view.set_coordinate_mode_bregma(False)
        self._save_general_settings()
        self._autosave_project_session()
        if had_session_journal:
            self._prompt_animal_number()
            if self.animal_number:
                self._write_session_log()
        self.refresh_live_position()
        self.redraw_views()
        self.set_status("Saved Bregma cleared; set a new reference before using Bregma coordinates.")

    def _restore_project_session(self, payload: dict[str, object]) -> None:
        config = payload.get("craniotomy_config")
        if isinstance(config, dict):
            self._apply_craniotomy_config(
                CraniotomyConfig(
                    diameter_mm=float(config.get("diameter_mm", self.diameter.value())),
                    seed_count=int(config.get("seed_count", self.seed_count.value())),
                    trajectory_points=int(config.get("trajectory_points", self.trajectory_points.value())),
                    cut_offset_dv_mm=float(config.get("cut_offset_dv_mm", self.cut_offset.value())),
                    max_depth_mm=float(config.get("max_depth_mm", self.drill_depth.value())),
                    depth_per_round_mm=float(config.get("depth_per_round_mm", self.depth_per_round.value())),
                    skull_thickness_mm=float(config.get("skull_thickness_mm", self.skull_thickness_mm.value())),
                    round_time_seconds=float(config.get("round_time_seconds", self.round_time_seconds.value())),
                    drill_rate_mm_per_s=float(config.get("drill_rate_mm_per_s", self.drill_rate_mm_per_s.value())),
                    auto_start_rounds=bool(config.get("auto_start_rounds", self.auto_start_rounds.isChecked())),
                    drilling_mode=str(config.get("drilling_mode", "boreholes")),
                    hole_spacing_mm=float(config.get("hole_spacing_mm", 0.5)),
                    delay_at_depth_seconds=float(config.get("delayAtDepth", 3.0)),
                )
            )
        injection_config = payload.get("injection_config")
        if isinstance(injection_config, dict):
            self._apply_injection_config_dict(injection_config)
        self.bregma_axis = self._session_axis(payload.get("bregma_axis"))
        self.bregma_yaw_deg = float(payload.get("bregma_yaw_deg", 0.0))
        self.lambda_axis = self._session_axis(payload.get("lambda_axis"))
        self.lambda_bregma = self._session_axis(payload.get("lambda_bregma"))
        animal_number = payload.get("animal_number")
        if animal_number and self.animal_number is None:
            self.animal_number = str(animal_number).strip()
        self.craniotomy_coordinate_system = str(payload.get("craniotomy_coordinate_system", "unknown" if payload.get("seeds") or payload.get("trajectory") else "bregma"))
        self.injection_sites_coordinate_system = str(payload.get("injection_sites_coordinate_system", "unknown" if payload.get("injection_sites") else "bregma"))
        project_anchor_bregma = self._session_axis(payload.get("anchor_bregma"))
        project_anchor2_bregma = self._session_axis(payload.get("anchor2_bregma"))
        self.anchor_reference_axis = self._session_axis(payload.get("anchor_reference_axis"))
        self.anchor2_reference_axis = self._session_axis(payload.get("anchor2_reference_axis"))
        legacy_anchor_axis = self._session_axis(payload.get("anchor_axis"))
        if project_anchor_bregma is not None:
            self.anchor_bregma = project_anchor_bregma
        if project_anchor2_bregma is not None:
            self.anchor2_bregma = project_anchor2_bregma
        elif self.anchor_bregma is None and legacy_anchor_axis is not None and self.bregma_axis is not None:
            self.anchor_bregma = tuple(legacy_anchor_axis[i] - self.bregma_axis[i] for i in range(3))
        self._sync_anchor_axis_from_bregma()
        self.coordinate_mode = "bregma" if payload.get("coordinate_mode") == "bregma" and self.bregma_axis else "axis"
        center = payload.get("craniotomy_center")
        if isinstance(center, dict):
            self.mid_ap.setValue(float(center.get("ap", self.mid_ap.value())))
            self.mid_ml.setValue(float(center.get("ml", self.mid_ml.value())))
            raw_dv = center.get("dv")
            self.craniotomy_center_dv = None if raw_dv is None else float(raw_dv)
            if self.craniotomy_center_dv is not None:
                self.mid_dv.setValue(self.craniotomy_center_dv)
        self.seeds = []
        for raw_seed in payload.get("seeds", []):
            if not isinstance(raw_seed, dict):
                continue
            self.seeds.append(SeedPoint(
                index=int(raw_seed["index"]), angle_deg=float(raw_seed["angle_deg"]),
                ap=float(raw_seed["ap"]), ml=float(raw_seed["ml"]),
                dv=None if raw_seed.get("dv") is None else float(raw_seed["dv"]),
                sampled_ap=None if raw_seed.get("sampled_ap") is None else float(raw_seed["sampled_ap"]),
                sampled_ml=None if raw_seed.get("sampled_ml") is None else float(raw_seed["sampled_ml"]),
            ))
        self.trajectory = [tuple(float(value) for value in point) for point in payload.get("trajectory", []) if isinstance(point, list) and len(point) == 3]
        raw_surface_state = payload.get("craniotomy_surface_validated", [])
        self.craniotomy_surface_validated = (
            [bool(value) for value in raw_surface_state[:len(self.trajectory)]]
            if isinstance(raw_surface_state, list) else []
        )
        if len(self.craniotomy_surface_validated) != len(self.trajectory):
            self.craniotomy_surface_validated = [False] * len(self.trajectory)
        self.selected_craniotomy_point_index = 0 if self.seeds else None
        self.drilled_depths = [float(value) for value in payload.get("drilled_depths", [])]
        self.frozen_points = [bool(value) for value in payload.get("frozen_points", [])]
        self._restore_borehole_progress(
            payload.get("borehole_signature", []), payload.get("borehole_depths", []),
            payload.get("frozen_boreholes", []),
        )
        self.current_seed_index = payload.get("current_seed_index") if isinstance(payload.get("current_seed_index"), int) else None
        if self.current_seed_index is not None and not 0 <= self.current_seed_index < len(self.seeds):
            self.current_seed_index = None
        self.current_target_depth_mm = float(payload.get("current_target_depth_mm", self._initial_target_depth()))
        self.injection_sites = []
        for raw_site in payload.get("injection_sites", []):
            if isinstance(raw_site, dict):
                self.injection_sites.append(InjectionSite(
                    ap=float(raw_site["ap"]), ml=float(raw_site["ml"]),
                    dv=None if raw_site.get("dv") is None else float(raw_site["dv"]),
                    generated=bool(raw_site.get("generated", False)),
                ))
        raw_injection_records = payload.get("injection_export_records", [])
        self.injection_export_records = [
            record for record in raw_injection_records if isinstance(record, dict)
        ] if isinstance(raw_injection_records, list) else []
        self.quick_locations = {}
        raw_locations = payload.get("quick_locations")
        if isinstance(raw_locations, dict):
            for name, raw_location in raw_locations.items():
                if isinstance(name, str) and isinstance(raw_location, dict):
                    self.quick_locations[name] = StoredLocation(
                        ap=float(raw_location["ap"]), ml=float(raw_location["ml"]), dv=float(raw_location["dv"]),
                        coordinate_system=str(raw_location.get("coordinate_system", "unknown")),
                    )
        # General settings are the durable source of saved Go To positions.
        # Keep positions from an older recoverable project session as a
        # migration path, without letting that snapshot overwrite newer saves.
        restored_named_locations = {}
        raw_named_locations = payload.get("named_locations")
        if isinstance(raw_named_locations, dict):
            for name, raw_location in raw_named_locations.items():
                if isinstance(name, str) and isinstance(raw_location, dict):
                    try:
                        coordinates = tuple(float(raw_location[axis]) for axis in ("ap", "ml", "dv"))
                        if name.strip() and all(math.isfinite(value) for value in coordinates):
                            restored_named_locations[name] = StoredLocation(*coordinates)
                    except (KeyError, TypeError, ValueError):
                        continue
        restored_named_locations.update(self.named_locations)
        self.named_locations = restored_named_locations
        overlay_name = payload.get("overlay_name")
        if isinstance(overlay_name, str):
            for index in range(self.overlay_combo.count()):
                candidate = self.overlay_combo.itemData(index)
                if candidate and Path(str(candidate)).name == overlay_name:
                    self.overlay_combo.setCurrentIndex(index)
                    break
        self.current_seed_spin.blockSignals(True)
        self.current_seed_spin.setRange(1, max(1, len(self.seeds)))
        self.current_seed_spin.setValue((self.current_seed_index or 0) + 1)
        self.current_seed_spin.blockSignals(False)
        self.update_coordinate_mode_buttons()
        self.top_view.set_coordinate_mode_bregma(self.coordinate_mode == "bregma")
        self.injection_sites_view.set_coordinate_mode_bregma(self.coordinate_mode == "bregma")
        self.update_seed_selector_label()
        self.refresh_craniotomy_points_list()
        self.update_current_target_depth_label()
        self.refresh_injection_sites_list()
        self.zoom_mode_combo.setCurrentIndex(max(0, min(2, int(payload.get("top_zoom_index", self.zoom_mode_combo.currentIndex())))))
        self.injection_sites_zoom_combo.setCurrentIndex(max(0, min(2, int(payload.get("injection_zoom_index", self.injection_sites_zoom_combo.currentIndex())))))
        self.tabs.setCurrentIndex(max(0, min(self.tabs.count() - 1, int(payload.get("active_tab", self.tabs.currentIndex())))))
        self.redraw_views()

        if self.craniotomy_coordinate_system != "bregma" or self.injection_sites_coordinate_system != "bregma":
            QMessageBox.information(self, "Previous Project Coordinates",
                "This older project did not record coordinate references. Its saved data is retained, "
                "but recreate the craniotomy and clear/load injection sites before using them for movement. "
                "Re-save A/B/C positions before using them. Named Bregma positions remain available.")

    def _save_general_settings(self) -> None:
        bindings = {}
        for name, edit in self.movement_key_edits.items():
            sequence = edit.keySequence()
            if not sequence.isEmpty():
                bindings[name] = int(sequence[0].toCombined())
        self._config_root_dir().mkdir(parents=True, exist_ok=True)
        payload = {
            "movement_keys": {name: bindings[name] for name in self.movement_key_bindings if name in bindings},
            "syringe_keys": {name: bindings[name] for name in self.syringe_key_bindings if name in bindings},
            "coordinate_mode": self.coordinate_mode,
            "bregma_axis": self.bregma_axis,
            "bregma_yaw_deg": self.bregma_yaw_deg,
            "anchor_bregma": self.anchor_bregma,
            "anchor2_bregma": self.anchor2_bregma,
            "anchor_reference_axis": self.anchor_reference_axis,
            "anchor2_reference_axis": self.anchor2_reference_axis,
            "lambda_axis": self.lambda_axis,
            "lambda_bregma": self.lambda_bregma,
            "animal_number": self.animal_number,
            "recent_injection_grid_configs": self.recent_injection_grid_configs,
            "validation_clearance_mm": self.validation_clearance_mm,
            "single_hole_drill_rate_mm_per_s": self.single_hole_rate_mm_per_s.value(),
            "single_hole_delay_at_depth": self.single_hole_delay_at_depth.value(),
            "drill_round_wait_seconds": self.drill_round_wait_seconds.value(),
            "drill_state_timeout_seconds": self.drill_state_timeout_seconds.value(),
            "drill_state_retries": self.drill_state_retries.value(),
            "drill_stop_threshold": self.drill_stop_threshold.value(),
            "home_axis": self.home_axis,
            "work_axis": self.work_axis,
            "named_locations": {
                name: {"ap": location.ap, "ml": location.ml, "dv": location.dv}
                for name, location in self.named_locations.items()
            },
            "axis_zero_reference": getattr(self, "axis_zero_reference", None),
            "window_geometry": getattr(self, "window_geometry", None),
        }
        if getattr(self.controller,"direct_api",False):
            for name in ("home_axis","work_axis","axis_zero_reference"):payload.pop(name,None)
            self._save_direct_control_settings()
        self._write_config_file(self._general_settings_path(), payload)

    def _apply_drill_state_timeout(self, value: float) -> None:
        timeout = float(value)
        self.controller.drill_state_timeout_seconds = timeout
        drive = getattr(self.controller, "drive", None)
        if drive is not None:
            drive.drill_state_timeout_seconds = timeout
        self._save_general_settings()

    def _apply_drill_state_retries(self, value: int) -> None:
        retries = int(value)
        self.controller.drill_state_retries = retries
        drive = getattr(self.controller, "drive", None)
        if drive is not None:
            drive.drill_state_retries = retries
        self._save_general_settings()

    def _load_general_settings(self) -> None:
        path = self._general_settings_path()
        if not path.exists():
            return
        try:
            payload = self._read_config_file(path)
            raw_named_locations = payload.get("named_locations", {})
            if isinstance(raw_named_locations, dict):
                for name, raw_location in raw_named_locations.items():
                    if not isinstance(name, str) or not name.strip() or not isinstance(raw_location, dict):
                        continue
                    try:
                        coordinates = tuple(float(raw_location[axis]) for axis in ("ap", "ml", "dv"))
                    except (KeyError, TypeError, ValueError):
                        continue
                    if all(math.isfinite(value) for value in coordinates):
                        self.named_locations[name] = StoredLocation(*coordinates)
            bindings = payload.get("movement_keys", {})
            for name, edit in self.movement_key_edits.items():
                value = bindings.get(name)
                if isinstance(value, int) and value:
                    self.movement_key_bindings[name] = value
                    edit.setKeySequence(QKeySequence(value))
            syringe_bindings = payload.get("syringe_keys", {})
            for name in self.syringe_key_bindings:
                value = syringe_bindings.get(name)
                if isinstance(value, int) and value:
                    self.syringe_key_bindings[name] = value
                    self.movement_key_edits[name].setKeySequence(QKeySequence(value))
            mode = payload.get("coordinate_mode")
            if mode in {"axis", "bregma"}:
                self.coordinate_mode = mode
            for name in ("bregma_axis", "anchor_bregma", "anchor2_bregma"):
                value = payload.get(name)
                if isinstance(value, list) and len(value) == 3:
                    setattr(self, name, tuple(float(item) for item in value))
            self.anchor_reference_axis = self._session_axis(payload.get("anchor_reference_axis"))
            self.anchor2_reference_axis = self._session_axis(payload.get("anchor2_reference_axis"))
            try:
                self.bregma_yaw_deg = float(payload.get("bregma_yaw_deg", 0.0))
            except (TypeError, ValueError):
                self.bregma_yaw_deg = 0.0
            legacy_anchor_axis = self._session_axis(payload.get("anchor_axis"))
            if self.anchor_bregma is None and legacy_anchor_axis is not None and self.bregma_axis is not None:
                self.anchor_bregma = tuple(legacy_anchor_axis[i] - self.bregma_axis[i] for i in range(3))
            self._sync_anchor_axis_from_bregma()
            self.window_geometry = payload.get("window_geometry")
            self.axis_zero_reference = payload.get("axis_zero_reference")
            self.home_axis = self._session_axis(payload.get("home_axis"))
            self.work_axis = self._session_axis(payload.get("work_axis"))
            self.lambda_axis = self._session_axis(payload.get("lambda_axis"))
            self.lambda_bregma = self._session_axis(payload.get("lambda_bregma"))
            animal_number = payload.get("animal_number")
            self.animal_number = str(animal_number).strip() if animal_number else None
            self._update_persistent_axis_location_labels()
            clearance = float(payload.get("validation_clearance_mm", 0.5))
            self.validation_clearance_mm = max(0.0, min(20.0, clearance)) if math.isfinite(clearance) else 0.5
            self.validation_clearance_edit.blockSignals(True)
            self.validation_clearance_edit.setValue(self.validation_clearance_mm)
            self.validation_clearance_edit.blockSignals(False)
            wait_seconds = payload.get("drill_round_wait_seconds", 10.0)
            try:
                wait_seconds = float(wait_seconds)
            except (TypeError, ValueError):
                wait_seconds = 10.0
            if not math.isfinite(wait_seconds):
                wait_seconds = 10.0
            self.drill_round_wait_seconds.blockSignals(True)
            self.drill_round_wait_seconds.setValue(max(0.0, min(3600.0, wait_seconds)))
            self.drill_round_wait_seconds.blockSignals(False)
            drill_timeout = payload.get("drill_state_timeout_seconds", 3.0)
            try:
                drill_timeout = float(drill_timeout)
            except (TypeError, ValueError):
                drill_timeout = 3.0
            if not math.isfinite(drill_timeout):
                drill_timeout = 3.0
            self.drill_state_timeout_seconds.blockSignals(True)
            self.drill_state_timeout_seconds.setValue(max(1.0, min(60.0, drill_timeout)))
            self.drill_state_timeout_seconds.blockSignals(False)
            try:
                drill_retries = int(payload.get("drill_state_retries", 4))
            except (TypeError, ValueError):
                drill_retries = 4
            self.drill_state_retries.blockSignals(True)
            self.drill_state_retries.setValue(max(0, min(10, drill_retries)))
            self.drill_state_retries.blockSignals(False)
            threshold = payload.get("drill_stop_threshold", 2700)
            if type(threshold) is int and 1 <= threshold <= 65535:
                self.drill_stop_threshold.setValue(threshold)
            single_hole_rate = payload.get("single_hole_drill_rate_mm_per_s")
            if single_hole_rate is None:
                single_hole_rate = self.drill_rate_mm_per_s.value()
            try:
                single_hole_rate = float(single_hole_rate)
                if math.isfinite(single_hole_rate):
                    self.single_hole_rate_mm_per_s.setValue(single_hole_rate)
            except (TypeError, ValueError):
                pass
            try:
                single_hole_delay = float(payload.get("single_hole_delay_at_depth", 3.0))
                if math.isfinite(single_hole_delay):
                    self.single_hole_delay_at_depth.setValue(max(0.0, single_hole_delay))
            except (TypeError, ValueError):
                pass
            recent_grids = payload.get("recent_injection_grid_configs", [])
            if isinstance(recent_grids, list):
                self.recent_injection_grid_configs = [
                    item for item in recent_grids
                    if isinstance(item, dict)
                ][:8]
            if hasattr(self, "injection_grid_recent_combo"):
                self._refresh_injection_grid_recent_combo()
            self.update_coordinate_mode_buttons()
            self.top_view.set_coordinate_mode_bregma(self.coordinate_mode == "bregma")
            self.injection_sites_view.set_coordinate_mode_bregma(self.coordinate_mode == "bregma")
        except (OSError, ValueError, TypeError, json.JSONDecodeError):
            self.set_status(f"Could not read settings from {path}")

    def restore_saved_window_geometry(self) -> None:
        # The planner always starts with the full workspace visible. Keep the
        # method as a compatibility hook for older settings files.
        self._start_maximized = True
    def reset_movement_key_bindings(self) -> None:
        for name, key in {
            "speed_decrease": Qt.Key.Key_Shift,
            "speed_increase": Qt.Key.Key_Ccedilla,
            "ml_left": Qt.Key.Key_Left,
            "ml_right": Qt.Key.Key_Right,
            "ap_anterior": Qt.Key.Key_Up,
            "ap_posterior": Qt.Key.Key_Down,
            "dv_up": Qt.Key.Key_PageUp,
            "dv_down": Qt.Key.Key_PageDown,
            "drill_toggle": Qt.Key.Key_D,
        }.items():
            self.movement_key_bindings[name] = int(key)
            self.movement_key_edits[name].setKeySequence(QKeySequence(key))
        for name, key in {
            "volume_down": Qt.Key.Key_F1,
            "volume_up": Qt.Key.Key_F2,
            "syringe_up": Qt.Key.Key_F3,
            "syringe_down": Qt.Key.Key_F4,
            "stop_injection": Qt.Key.Key_Escape,
        }.items():
            self.syringe_key_bindings[name] = int(key)
            self.movement_key_edits[name].setKeySequence(QKeySequence(key))
        self.set_status("Movement keys reset to defaults")

    def _craniotomy_config(self) -> CraniotomyConfig:
        return CraniotomyConfig(
            diameter_mm=float(self.diameter.value()),
            seed_count=int(self.seed_count.value()),
            trajectory_points=int(self.trajectory_points.value()),
            cut_offset_dv_mm=float(self.cut_offset.value()),
            max_depth_mm=float(self.drill_depth.value()),
            depth_per_round_mm=float(self.depth_per_round.value()),
            skull_thickness_mm=float(self.skull_thickness_mm.value()),
            round_time_seconds=float(self.round_time_seconds.value()),
            drill_rate_mm_per_s=float(self.drill_rate_mm_per_s.value()),
            auto_start_rounds=bool(self.auto_start_rounds.isChecked()),
            drilling_mode=str(self.drilling_mode_combo.currentData() or "boreholes"),
            hole_spacing_mm=float(self.hole_spacing_mm.value()),
            delay_at_depth_seconds=float(self.delay_at_depth.value()),
        )

    def _apply_craniotomy_config(self, config: CraniotomyConfig) -> None:
        self.diameter.setValue(config.diameter_mm)
        self.seed_count.setValue(config.seed_count)
        self.trajectory_points.setValue(config.trajectory_points)
        self.cut_offset.setValue(config.cut_offset_dv_mm)
        self.drill_depth.setValue(config.max_depth_mm)
        self.depth_per_round.setValue(config.depth_per_round_mm)
        self.skull_thickness_mm.setValue(config.skull_thickness_mm)
        self.round_time_seconds.setValue(config.round_time_seconds)
        self.drill_rate_mm_per_s.setValue(config.drill_rate_mm_per_s)
        self.auto_start_rounds.setChecked(config.auto_start_rounds)
        mode_index = self.drilling_mode_combo.findData(config.drilling_mode)
        self.drilling_mode_combo.setCurrentIndex(mode_index if mode_index >= 0 else self.drilling_mode_combo.findData("boreholes"))
        self.hole_spacing_mm.setValue(config.hole_spacing_mm)
        self.delay_at_depth.setValue(config.delay_at_depth_seconds)
        self.hole_spacing_mm.setEnabled(config.drilling_mode == "boreholes")
        self.trajectory_points.setEnabled(config.drilling_mode != "boreholes")
        self.depth_legend.set_depth_scale(self.skull_thickness_mm.value(), self.current_target_depth_mm)
        self.update_current_target_depth_label()
        self.redraw_views()

    def _injection_config_dict(self) -> dict[str, object]:
        settings = self._injection_protocol_settings()
        return {
            "main_volume_nl": settings.main_volume_nl,
            "insertion_rate_nl_min": settings.insertion_rate_nl_min,
            "main_rate_nl_min": settings.main_rate_nl_min,
            "injection_depth_mm": settings.injection_depth_mm,
            "insert_retract_speed_um_s": settings.insert_retract_speed_um_s,
            "overshoot_mm": settings.overshoot_mm,
            "post_inject_pause_s": settings.post_inject_pause_s,
            "block_test_volume_nl": self._rounded_test_volume(),
            "block_check_enabled": bool(self.block_check.isChecked()),
            "confirm_insertion_enabled": bool(self.confirm_insertion_check.isChecked()),
            "confirm_insertion_enabled": bool(self.confirm_insertion_check.isChecked()),
        }

    def _apply_injection_config_dict(self, config: dict[str, object]) -> None:
        self._set_number_edit(self.single_injection_volume_nl, int(round(float(config.get("main_volume_nl", 100)))))
        self._set_number_edit(self.insertion_injection_rate_nl_min, float(config.get("insertion_rate_nl_min", 100.0)))
        self._set_number_edit(self.main_injection_rate_nl_min, float(config.get("main_rate_nl_min", 100.0)))
        self._set_number_edit(self.injection_depth_mm, float(config.get("injection_depth_mm", 0.2)))
        self._set_number_edit(self.insert_retract_speed_um_s, float(config.get("insert_retract_speed_um_s", 20.0)))
        self._set_number_edit(self.movement_overshoot_mm, float(config.get("overshoot_mm", 0.05)))
        self._set_number_edit(self.post_inject_pause_s, float(config.get("post_inject_pause_s", 5.0)))
        self._set_number_edit(self.block_test_volume_nl, int(round(float(config.get("block_test_volume_nl", 20)))))
        self.block_check.setChecked(bool(config.get("block_check_enabled", True)))
        self.confirm_insertion_check.setChecked(bool(config.get("confirm_insertion_enabled", True)))
        self.confirm_insertion_check.setChecked(bool(config.get("confirm_insertion_enabled", True)))
        self.round_single_injection_volume_up()
        self.round_test_volume_to_supported()
        self.update_injection_rate_label()
        self.refresh_injection_sequence_summary()

    def _write_config_file(self, path: Path, payload: dict[str, object]) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(payload, indent=2), encoding="utf-8")

    def _read_config_file(self, path: Path) -> dict[str, object]:
        return json.loads(path.read_text(encoding="utf-8"))

    def _save_last_used_configs(self) -> None:
        self._write_config_file(
            self._last_used_config_path("injection"),
            self._injection_config_dict(),
        )
        self._write_config_file(
            self._last_used_config_path("craniotomy"),
            {
                "diameter_mm": self._craniotomy_config().diameter_mm,
                "seed_count": self._craniotomy_config().seed_count,
                "trajectory_points": self._craniotomy_config().trajectory_points,
                "cut_offset_dv_mm": self._craniotomy_config().cut_offset_dv_mm,
                "max_depth_mm": self._craniotomy_config().max_depth_mm,
                "depth_per_round_mm": self._craniotomy_config().depth_per_round_mm,
                "skull_thickness_mm": self._craniotomy_config().skull_thickness_mm,
                "round_time_seconds": self._craniotomy_config().round_time_seconds,
                "drill_rate_mm_per_s": self._craniotomy_config().drill_rate_mm_per_s,
                "auto_start_rounds": self._craniotomy_config().auto_start_rounds,
                "drilling_mode": self._craniotomy_config().drilling_mode,
                "hole_spacing_mm": self._craniotomy_config().hole_spacing_mm,
                "delayAtDepth": self._craniotomy_config().delay_at_depth_seconds,
            },
        )

    def _load_last_used_configs(self) -> None:
        injection_path = self._last_used_config_path("injection")
        if injection_path.exists():
            try:
                self._apply_injection_config_dict(self._read_config_file(injection_path))
            except Exception:
                pass
        craniotomy_path = self._last_used_config_path("craniotomy")
        if craniotomy_path.exists():
            try:
                self._apply_craniotomy_config(
                    CraniotomyConfig(
                        diameter_mm=float(self._read_config_file(craniotomy_path).get("diameter_mm", 3.2)),
                        seed_count=int(self._read_config_file(craniotomy_path).get("seed_count", 6)),
                        trajectory_points=int(self._read_config_file(craniotomy_path).get("trajectory_points", 60)),
                        cut_offset_dv_mm=float(self._read_config_file(craniotomy_path).get("cut_offset_dv_mm", 0.0)),
                        max_depth_mm=float(self._read_config_file(craniotomy_path).get("max_depth_mm", 0.2)),
                        depth_per_round_mm=float(self._read_config_file(craniotomy_path).get("depth_per_round_mm", 0.05)),
                        skull_thickness_mm=float(self._read_config_file(craniotomy_path).get("skull_thickness_mm", 0.25)),
                        round_time_seconds=float(self._read_config_file(craniotomy_path).get("round_time_seconds", 60.0)),
                        drill_rate_mm_per_s=float(self._read_config_file(craniotomy_path).get("drill_rate_mm_per_s", 0.01)),
                        auto_start_rounds=bool(self._read_config_file(craniotomy_path).get("auto_start_rounds", True)),
                        drilling_mode=str(self._read_config_file(craniotomy_path).get("drilling_mode", "boreholes")),
                        hole_spacing_mm=float(self._read_config_file(craniotomy_path).get("hole_spacing_mm", 0.5)),
                        delay_at_depth_seconds=float(self._read_config_file(craniotomy_path).get("delayAtDepth", 3.0)),
                    )
                )
            except Exception:
                pass

    def save_injection_config(self) -> None:
        directory = self._config_dir("injection")
        path_str, _selected = QFileDialog.getSaveFileName(
            self,
            "Save Injection Config",
            str(directory / "injection_config.json"),
            "JSON Files (*.json)",
        )
        if not path_str:
            return
        path = Path(path_str)
        if path.suffix.lower() != ".json":
            path = path.with_suffix(".json")
        payload = self._injection_config_dict()
        self._write_config_file(path, payload)
        self._write_config_file(self._last_used_config_path("injection"), payload)
        self.set_status(f"Saved injection config to {path}")

    def load_injection_config(self) -> None:
        directory = self._config_dir("injection")
        path_str, _selected = QFileDialog.getOpenFileName(
            self,
            "Load Injection Config",
            str(directory),
            "JSON Files (*.json)",
        )
        if not path_str:
            return
        path = Path(path_str)
        payload = self._read_config_file(path)
        self._apply_injection_config_dict(payload)
        self._write_config_file(self._last_used_config_path("injection"), self._injection_config_dict())
        self.set_status(f"Loaded injection config from {path}")

    def save_craniotomy_config(self) -> None:
        directory = self._config_dir("craniotomy")
        path_str, _selected = QFileDialog.getSaveFileName(
            self,
            "Save Craniotomy Config",
            str(directory / "craniotomy_config.json"),
            "JSON Files (*.json)",
        )
        if not path_str:
            return
        path = Path(path_str)
        if path.suffix.lower() != ".json":
            path = path.with_suffix(".json")
        config = self._craniotomy_config()
        payload = {
            "diameter_mm": config.diameter_mm,
            "seed_count": config.seed_count,
            "trajectory_points": config.trajectory_points,
            "cut_offset_dv_mm": config.cut_offset_dv_mm,
            "max_depth_mm": config.max_depth_mm,
            "depth_per_round_mm": config.depth_per_round_mm,
            "skull_thickness_mm": config.skull_thickness_mm,
            "round_time_seconds": config.round_time_seconds,
            "drill_rate_mm_per_s": config.drill_rate_mm_per_s,
            "auto_start_rounds": config.auto_start_rounds,
            "drilling_mode": config.drilling_mode,
            "hole_spacing_mm": config.hole_spacing_mm,
            "delayAtDepth": config.delay_at_depth_seconds,
        }
        self._write_config_file(path, payload)
        self._write_config_file(self._last_used_config_path("craniotomy"), payload)
        self.set_status(f"Saved craniotomy config to {path}")

    def load_craniotomy_config(self) -> None:
        if not self._require_idle("Load Craniotomy Settings"):
            return
        directory = self._config_dir("craniotomy")
        path_str, _selected = QFileDialog.getOpenFileName(
            self,
            "Load Craniotomy Config",
            str(directory),
            "JSON Files (*.json)",
        )
        if not path_str:
            return
        path = Path(path_str)
        payload = self._read_config_file(path)
        config = CraniotomyConfig(
            diameter_mm=float(payload.get("diameter_mm", 3.2)),
            seed_count=int(payload.get("seed_count", 6)),
            trajectory_points=int(payload.get("trajectory_points", 60)),
            cut_offset_dv_mm=float(payload.get("cut_offset_dv_mm", 0.0)),
            max_depth_mm=float(payload.get("max_depth_mm", 0.2)),
            depth_per_round_mm=float(payload.get("depth_per_round_mm", 0.05)),
            skull_thickness_mm=float(payload.get("skull_thickness_mm", 0.25)),
            round_time_seconds=float(payload.get("round_time_seconds", 60.0)),
            drill_rate_mm_per_s=float(payload.get("drill_rate_mm_per_s", 0.01)),
            auto_start_rounds=bool(payload.get("auto_start_rounds", True)),
            drilling_mode=str(payload.get("drilling_mode", "boreholes")),
            hole_spacing_mm=float(payload.get("hole_spacing_mm", 0.5)),
            delay_at_depth_seconds=float(payload.get("delayAtDepth", 3.0)),
        )
        self._apply_craniotomy_config(config)
        self._write_config_file(
            self._last_used_config_path("craniotomy"),
            {
                "diameter_mm": config.diameter_mm,
                "seed_count": config.seed_count,
                "trajectory_points": config.trajectory_points,
                "cut_offset_dv_mm": config.cut_offset_dv_mm,
                "max_depth_mm": config.max_depth_mm,
                "depth_per_round_mm": config.depth_per_round_mm,
                "skull_thickness_mm": config.skull_thickness_mm,
                "round_time_seconds": config.round_time_seconds,
                "drill_rate_mm_per_s": config.drill_rate_mm_per_s,
                "auto_start_rounds": config.auto_start_rounds,
                "drilling_mode": config.drilling_mode,
                "hole_spacing_mm": config.hole_spacing_mm,
                "delayAtDepth": config.delay_at_depth_seconds,
            },
        )
        self.set_status(f"Loaded craniotomy config from {path}")

    def set_status(self, message: str) -> None:
        self.current_action = message or "Trajectory"
        if hasattr(self, "event_log"):
            self.event_log.write("ui.status", message=self.current_action)
        if hasattr(self, "action_status_label"):
            brief_source = " ".join(self.current_action.split())
            is_injection_summary = brief_source.startswith("Injection ") and ":" in brief_source
            is_injection_metrics = is_injection_summary and "µm" in brief_source and "nL" in brief_source
            if brief_source.split() and brief_source.split()[0].rstrip(":").lower() == "status":
                brief_source = (
                    brief_source.partition(":")[2].strip()
                    if ":" in brief_source
                    else " ".join(brief_source.split()[1:])
                )
            if not is_injection_metrics:
                for separator in ((";", "!", "?") if is_injection_summary else (";", ":", "!", "?")):
                    brief_source = brief_source.partition(separator)[0]
            words = brief_source.split()
            brief_message = (
                brief_source if is_injection_metrics
                else " ".join(words[:5 if is_injection_summary else 4]) if words else "Ready now"
            )
            if len(words) == 1:
                brief_message = f"{brief_message} now"
            self.action_status_label.setText(f"Status: {brief_message}")

    def update_move_speed_label(self) -> None:
        self.move_speed_label.setText(f"Step: {self.move_speed_step_mm:g} mm")
        self._fit_coordinate_header()

    def eventFilter(self, watched, event) -> bool:  # noqa: N802
        if hasattr(self, "event_log"):
            if event.type() == QEvent.Type.FocusOut and isinstance(
                watched, (QLineEdit, QComboBox, QDoubleSpinBox, QSpinBox)
            ):
                if isinstance(watched, QComboBox):
                    value = {"text": watched.currentText(), "data": watched.currentData()}
                elif isinstance(watched, (QDoubleSpinBox, QSpinBox)):
                    value = watched.value()
                else:
                    value = watched.text()
                self.event_log.write(
                    "ui.field_commit",
                    widget_type=type(watched).__name__,
                    object_name=watched.objectName() or None,
                    value=value,
                )
            elif event.type() == QEvent.Type.KeyPress:
                self.event_log.write(
                    "ui.key_press",
                    key=QKeySequence(int(event.key()) | event.modifiers().value).toString(),
                    auto_repeat=bool(event.isAutoRepeat()),
                    focus=type(QApplication.focusWidget()).__name__ if QApplication.focusWidget() else None,
                    operation_active=self._motion_is_active(),
                )
            elif event.type() == QEvent.Type.MouseButtonRelease and isinstance(watched, QAbstractButton):
                self.event_log.write(
                    "ui.button_click",
                    text=watched.text(),
                    object_name=watched.objectName() or None,
                    checked=watched.isChecked() if watched.isCheckable() else None,
                )
        if event.type() != QEvent.Type.KeyPress:
            return super().eventFilter(watched, event)
        key = event.key()
        combined_key = int(key) | event.modifiers().value
        emergency_binding = self.syringe_key_bindings.get("stop_injection", int(Qt.Key.Key_Escape))
        emergency_key = key == Qt.Key.Key_Escape or self._key_matches_binding(
            emergency_binding, key, combined_key
        )
        drilling_active = (
            (self.drill_thread is not None and self.drill_thread.is_alive())
            or (self.single_hole_thread is not None and self.single_hole_thread.is_alive())
        )
        if emergency_key and (drilling_active or self._motion_is_active() or self._manual_syringe_queue_is_active()):
            self.emergency_stop_all()
            return True
        if drilling_active and not emergency_key:
            # During drilling, keyboard input is deliberately fail-closed:
            # only the emergency key is accepted until the worker is idle.
            return True
        if self.validation_move_active and key == Qt.Key.Key_Escape:
            if self.validation_move_cancel_callback is not None:
                self.validation_move_cancel_callback()
            return True
        if key == Qt.Key.Key_Escape and self.single_hole_thread is not None and self.single_hole_thread.is_alive():
            self.cancel_single_hole(emergency=True)
            return True
        if key == Qt.Key.Key_Escape and self.single_hole_paused:
            self.cancel_single_hole(emergency=True)
            return True
        if (
            key == Qt.Key.Key_Escape
            and self.drill_thread is not None
            and self.drill_thread.is_alive()
        ):
            # Escape pauses the active craniotomy round and lets its worker
            # retract safely; completed point depths remain available to resume.
            self.pause_drilling_round()
            return True
        if key == Qt.Key.Key_Escape and QApplication.activeModalWidget() is None:
            if self._keyboard_move_active or self._keyboard_move_queue:
                self.cancel_keyboard_move_queue()
                return True
            if self.freeze_draw_btn.isChecked():
                self.freeze_draw_btn.setChecked(False)
                return True
            if self.unfreeze_draw_btn.isChecked():
                self.unfreeze_draw_btn.setChecked(False)
                return True
        # Ordinary options/confirmation dialogs must not turn navigation keys
        # into physical motion. Only the dedicated site-validation modal opts in.
        modal=QApplication.activeModalWidget()
        if modal is not None and modal.property("usb_calibration_window"):
            combined_key = int(key) | event.modifiers().value
            if key == Qt.Key.Key_Escape:
                stop = modal.findChild(QPushButton, "stopCalibrationJogButton")
                if stop is not None and stop.isEnabled(): stop.click()
                return True
            if self._focus_is_editable():
                return super().eventFilter(watched, event)
            step_combo = modal.findChild(QComboBox, "calibrationAxisStep")
            if self._key_matches_binding(self.movement_key_bindings["speed_decrease"], key, combined_key):
                if step_combo is not None: step_combo.setCurrentIndex(max(0, step_combo.currentIndex()-1))
                return True
            if self._key_matches_binding(self.movement_key_bindings["speed_increase"], key, combined_key):
                if step_combo is not None: step_combo.setCurrentIndex(min(step_combo.count()-1, step_combo.currentIndex()+1))
                return True
            movement_keys = (
                ("ml_left", "ML", "Minus"), ("ml_right", "ML", "Plus"),
                ("ap_anterior", "AP", "Plus"), ("ap_posterior", "AP", "Minus"),
                ("dv_up", "DV", "Minus"), ("dv_down", "DV", "Plus"),
            )
            for binding_name, axis, direction in movement_keys:
                if self._key_matches_binding(self.movement_key_bindings[binding_name], key, combined_key):
                    button = modal.findChild(QPushButton, "calibrationJog" + axis + direction)
                    if button is not None and button.isEnabled(): button.click()
                    return True
            for binding_name, direction in (("syringe_up", "Plus"), ("syringe_down", "Minus")):
                if self._key_matches_binding(self.syringe_key_bindings[binding_name], key, combined_key):
                    button = modal.findChild(QPushButton, "calibrationJogPISTON" + direction)
                    if button is not None and button.isEnabled(): button.click()
                    return True
        if (
            modal is not None
            and modal.property("craniotomy_surface_dialog")
            and self._key_matches_binding(self.movement_key_bindings["drill_toggle"], key, combined_key)
        ):
            if event.isAutoRepeat():
                return True
            try:
                if self.controller.has_active_motion():
                    self.set_status("Movement still active.")
                else:
                    currently_on = bool(self.controller.reported_drill_state())
                    requested_state = not currently_on
                    self.controller.set_drill_power(requested_state)
                    self.set_status("Drill ON confirmed." if requested_state else "Drill OFF confirmed.")
            except Exception as exc:
                self.set_status("Drill toggle failed.")
                QMessageBox.warning(self, "Drill Power", str(exc))
            return True
        if modal is not None and not (self.validation_modal_active and modal.property("allow_motor_shortcuts")):
            return super().eventFilter(watched,event)
        if self.single_hole_thread is not None and self.single_hole_thread.is_alive():
            return super().eventFilter(watched, event)
        if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and self._focus_is_editable():
            focus_widget = QApplication.focusWidget()
            if focus_widget is not None:
                focus_widget.clearFocus()
            self.setFocus(Qt.OtherFocusReason)
            return True
        if self._focus_is_editable():
            return super().eventFilter(watched, event)
        combined_key = int(key) | event.modifiers().value
        validation_active = self.validation_modal_active
        protocol_injection_running = self.injection_thread is not None and self.injection_thread.is_alive()
        manual_syringe_running = self._manual_syringe_queue_is_active()
        injection_running = protocol_injection_running or manual_syringe_running
        if injection_running and not validation_active:
            if self._key_matches_binding(self.syringe_key_bindings["stop_injection"], key, combined_key):
                self.stop_injection()
                return True
        if protocol_injection_running and not validation_active:
            blocked_bindings = [
                *self.movement_key_bindings.values(),
                self.syringe_key_bindings["volume_down"],
                self.syringe_key_bindings["volume_up"],
                self.syringe_key_bindings["syringe_up"],
                self.syringe_key_bindings["syringe_down"],
            ]
            if any(self._key_matches_binding(binding, key, combined_key) for binding in blocked_bindings):
                return True
        if self.nudge_all_sites_active and not validation_active:
            for name in ("volume_down", "volume_up", "syringe_up", "syringe_down"):
                if self._key_matches_binding(self.syringe_key_bindings[name], key, combined_key):
                    return True
        if not validation_active and self._key_matches_binding(self.syringe_key_bindings["volume_down"], key, combined_key):
            self.adjust_manual_injection_volume(-1)
            return True
        if not validation_active and self._key_matches_binding(self.syringe_key_bindings["volume_up"], key, combined_key):
            self.adjust_manual_injection_volume(1)
            return True
        if not validation_active and self._key_matches_binding(self.syringe_key_bindings["syringe_up"], key, combined_key):
            self.manual_syringe_step(up=True)
            return True
        if not validation_active and self._key_matches_binding(self.syringe_key_bindings["syringe_down"], key, combined_key):
            self.manual_syringe_step(up=False)
            return True
        if not validation_active and self._key_matches_binding(self.syringe_key_bindings["stop_injection"], key, combined_key):
            # Escape is configured as the injection Stop shortcut, but outside
            # an active injection it must not launch a syringe position query.
            if injection_running:
                self.stop_injection()
            return True
        if not validation_active and self._key_matches_binding(self.movement_key_bindings["drill_toggle"], key, combined_key):
            self.activate_stereodrive_drill()
            return True
        if self._key_matches_binding(self.movement_key_bindings["speed_decrease"], key, combined_key):
            self.adjust_move_speed(-1)
            return True
        if self._key_matches_binding(self.movement_key_bindings["speed_increase"], key, combined_key):
            self.adjust_move_speed(1)
            return True
        allowed_axes = None
        if modal is not None:
            axis_setting = modal.property("allowed_motor_axes")
            if axis_setting is not None:
                allowed_axes = {axis.strip().upper() for axis in str(axis_setting).split(",")}
        for binding, axis, positive, label in (
            (self.movement_key_bindings["ml_left"], "ML", False, "ML left"),
            (self.movement_key_bindings["ml_right"], "ML", True, "ML right"),
            (self.movement_key_bindings["ap_anterior"], "AP", True, "AP anterior"),
            (self.movement_key_bindings["ap_posterior"], "AP", False, "AP posterior"),
            (self.movement_key_bindings["dv_up"], "DV", False, "DV up"),
            (self.movement_key_bindings["dv_down"], "DV", True, "DV down"),
        ):
            if self._key_matches_binding(binding, key, combined_key):
                if allowed_axes is not None and axis not in allowed_axes:
                    return True
                if self.nudge_all_sites_active and axis in {"AP", "ML"}:
                    self.nudge_all_injection_sites(axis, positive, label)
                    return True
                self.keyboard_nudge(axis, positive, label, auto_repeat=event.isAutoRepeat())
                return True
        return super().eventFilter(watched, event)

    @staticmethod
    def _key_matches_binding(binding: int, key: int, combined_key: int) -> bool:
        """Match normal shortcuts and modifier-only keys such as Shift."""
        return combined_key == binding or int(key) == binding

    def _focus_is_editable(self) -> bool:
        focus_widget = QApplication.focusWidget()
        return isinstance(focus_widget, (QLineEdit, QComboBox, QPlainTextEdit, QKeySequenceEdit, QDoubleSpinBox, QSpinBox))

    def _beep(self):
        QApplication.beep()

    @staticmethod
    def _move_speed_tone_pcm(speed_mm: float) -> tuple[bytes, float]:
        """Build a half-second tone whose pitch tracks the selected movement step."""
        sample_rate = 22050
        duration_seconds = 0.5
        fade_seconds = 0.1
        minimum_hz, maximum_hz = 440.0, 1760.0
        speed_ratio = (speed_mm - MOVE_SPEED_OPTIONS_MM[0]) / (
            MOVE_SPEED_OPTIONS_MM[-1] - MOVE_SPEED_OPTIONS_MM[0]
        )
        frequency_hz = minimum_hz + max(0.0, min(1.0, speed_ratio)) * (maximum_hz - minimum_hz)
        sample_count = int(sample_rate * duration_seconds)
        fade_samples = int(sample_rate * fade_seconds)
        samples = array("h")
        amplitude = 0.22 * 32767
        for sample_index in range(sample_count):
            fade_in = min(1.0, sample_index / fade_samples)
            fade_out = min(1.0, (sample_count - 1 - sample_index) / fade_samples)
            envelope = max(0.0, min(fade_in, fade_out))
            value = amplitude * envelope * math.sin(2.0 * math.pi * frequency_hz * sample_index / sample_rate)
            samples.append(int(value))
        return samples.tobytes(), frequency_hz

    def _play_move_speed_tone(self) -> None:
        if QAudioSink is None or QMediaDevices is None:
            # Keep speed feedback audible on custom builds lacking QtMultimedia.
            QApplication.beep()
            return
        try:
            device = QMediaDevices.defaultAudioOutput()
            if device.isNull():
                QApplication.beep()
                return
            self._stop_move_speed_tone()
            pcm, _frequency_hz = self._move_speed_tone_pcm(self.move_speed_step_mm)
            audio_format = QAudioFormat()
            audio_format.setSampleRate(22050)
            audio_format.setChannelCount(1)
            audio_format.setSampleFormat(QAudioFormat.SampleFormat.Int16)
            buffer = QBuffer(self)
            buffer.setData(QByteArray(pcm))
            if not buffer.open(QIODevice.OpenModeFlag.ReadOnly):
                return
            sink = QAudioSink(device, audio_format, self)
            sink.setVolume(0.7)
            self._move_speed_audio_buffer = buffer
            self._move_speed_audio_sink = sink
            sink.start(buffer)
            self._move_speed_audio_cleanup.start(700)
        except Exception:
            # Audio is nonessential feedback and must never prevent movement.
            self._stop_move_speed_tone()
            QApplication.beep()

    def _stop_move_speed_tone(self) -> None:
        self._move_speed_audio_cleanup.stop()
        sink, buffer = self._move_speed_audio_sink, self._move_speed_audio_buffer
        self._move_speed_audio_sink = None
        self._move_speed_audio_buffer = None
        if sink is not None:
            sink.stop()
            sink.deleteLater()
        if buffer is not None:
            buffer.close()
            buffer.deleteLater()

    def adjust_move_speed(self, direction: int) -> None:
        current_index = min(
            range(len(MOVE_SPEED_OPTIONS_MM)),
            key=lambda index: abs(MOVE_SPEED_OPTIONS_MM[index] - self.move_speed_step_mm),
        )
        next_index = max(0, min(len(MOVE_SPEED_OPTIONS_MM) - 1, current_index + direction))
        if next_index == current_index:
            return
        self.move_speed_step_mm = MOVE_SPEED_OPTIONS_MM[next_index]
        self.update_move_speed_label()
        self.set_status(f"Move speed set to {self.move_speed_step_mm:g} mm")
        self._play_move_speed_tone()

    def keyboard_nudge(self, axis: str, positive: bool, label: str, *, auto_repeat: bool = False) -> None:
        step = float(self.move_speed_step_mm)
        if hasattr(self, "event_log"):
            self.event_log.write("movement.keyboard_request", axis=axis, positive=positive,
                                 step_mm=step, auto_repeat=auto_repeat)
        if getattr(self,"restart_required",False):
            self.event_log.write("movement.keyboard_ignored", reason="restart_required", axis=axis)
            return
        if self.injection_thread is not None and self.injection_thread.is_alive() and not self.validation_modal_active:
            self.event_log.write("movement.keyboard_ignored", reason="injection_active", axis=axis)
            return
        if self._focus_is_editable():
            self.event_log.write("movement.keyboard_ignored", reason="editable_field_focused", axis=axis)
            return
        if auto_repeat and self._cancelled_nudge_direction == (axis, positive):
            self.event_log.write("movement.keyboard_ignored", reason="cancelled_direction_repeat", axis=axis)
            return
        if not auto_repeat:
            self._cancelled_nudge_direction = None
        if self._motion_is_active() and not self._keyboard_move_active and not self.validation_modal_active:
            self.event_log.write("movement.keyboard_ignored", reason="another_operation_active", axis=axis)
            return
        reverse_active = False
        reversal_cleared = False
        with self._keyboard_move_lock:
            removed = 0
            # A reversal supersedes stale, not-yet-started steps on this axis.
            # Keep queued work for other axes in its original order.
            previous_direction = next(
                (queued_positive for queued_axis, queued_positive, _, _ in reversed(self._keyboard_move_queue)
                 if queued_axis == axis),
                None,
            )
            if previous_direction is not None and previous_direction != positive:
                retained = [move for move in self._keyboard_move_queue if move[0] != axis]
                removed = len(self._keyboard_move_queue) - len(retained)
                self._keyboard_move_queue = retained
                reversal_cleared = True
            if (self._keyboard_move_active and self._keyboard_move_current_axis == axis
                    and self._keyboard_move_cancelled):
                retained = [move for move in self._keyboard_move_queue if move[0] != axis]
                removed += len(self._keyboard_move_queue) - len(retained)
                self._keyboard_move_queue = retained
                reversal_cleared = True
            elif (self._keyboard_move_active and self._keyboard_move_current_axis == axis
                  and self._keyboard_move_current_positive != positive):
                retained = [move for move in self._keyboard_move_queue if move[0] != axis]
                removed += len(self._keyboard_move_queue) - len(retained)
                self._keyboard_move_queue = retained
                self._keyboard_move_cancelled = True
                # The first opposite-direction pulse is cancellation-only.  Do
                # not enqueue a reverse move until the user presses again after
                # Stop has reconciled the current position.
                self._keyboard_move_resume_after_cancel = False
                reverse_active = True
                reversal_cleared = True
            combined = False
            if not reversal_cleared:
                if (self._keyboard_move_queue
                        and self._keyboard_move_queue[-1][0] == axis
                        and self._keyboard_move_queue[-1][1] == positive):
                    previous_axis, previous_positive, previous_label, previous_step = self._keyboard_move_queue[-1]
                    self._keyboard_move_queue[-1] = (
                        previous_axis, previous_positive, previous_label,
                        round(previous_step + step, 12),
                    )
                    combined = True
                else:
                    self._keyboard_move_queue.append((axis, positive, label, step))
            pending = len(self._keyboard_move_queue)
            queued_distance = self._keyboard_move_queue[-1][3] if self._keyboard_move_queue else 0.0
        if reverse_active:
            self.set_status(
                f"{axis} direction changed; stopping the current move and clearing its queue. "
                f"Press again to move {label.lower()}."
            )
        elif reversal_cleared:
            self.set_status(
                f"{axis} direction changed; cleared {removed} pending move(s). "
                f"Press again to move {label.lower()}."
            )
        elif removed:
            self.set_status(
                f"{axis} direction changed; cleared {removed} pending move(s). "
                f"Press again to move {label.lower()}."
            )
        elif combined:
            self.set_status(f"Combined {label} steps into a {queued_distance:g} mm move ({pending} pending).")
        else:
            self.set_status(f"{label} queued for {step:g} mm ({pending} pending).")
        if reverse_active:
            threading.Thread(target=self._stop_keyboard_move_for_reversal, daemon=True).start()
            return
        if reversal_cleared:
            return
        self.event_log.write("movement.keyboard_queued", axis=axis, positive=positive,
                             step_mm=step, queued_distance_mm=queued_distance,
                             pending_count=pending)
        if not self._keyboard_move_active:
            self._start_next_keyboard_move()

    def _stop_keyboard_move_for_reversal(self) -> None:
        try:
            self.controller.stop()
        except Exception as exc:
            self.status_signal.emit(f"Could not stop {self._keyboard_move_current_axis or 'axis'} movement: {exc}")

    def _start_next_keyboard_move(self) -> None:
        with self._keyboard_move_lock:
            if self._keyboard_move_active or not self._keyboard_move_queue or self._keyboard_move_cancelled:
                return
            first_move = not self._keyboard_move_active
            queued_snapshot = list(self._keyboard_move_queue)
        if first_move:
            try:
                self.prepare_keyboard_move_sequence(queued_snapshot)
            except Exception as exc:
                with self._keyboard_move_lock:
                    self._keyboard_move_queue.clear()
                QMessageBox.warning(self, "Keyboard movement", str(exc))
                return
        with self._keyboard_move_lock:
            if not self._keyboard_move_queue or self._keyboard_move_cancelled:
                return
            move = self._keyboard_move_queue.pop(0)
            self._keyboard_move_active = True
        axis, positive, label, step = move
        self.event_log.write("movement.keyboard_started", axis=axis, positive=positive, step_mm=step)
        with self._keyboard_move_lock:
            self._keyboard_move_current_axis = axis
            self._keyboard_move_current_positive = positive
        try:
            start_position = self.get_gui_position()
            target_position = list(start_position)
            target_position[("AP", "ML", "DV").index(axis)] += step if positive else -step
            self._estimated_move = {
                "axis": axis,
                "start": start_position,
                "target": tuple(target_position),
                "started": time.monotonic(),
                "duration": max(0.12, abs(step) / 2.0),
            }
            self.controller.prepare_motion()
            self.controller.set_nudge_step(axis, step)
            self.controller.nudge_axis(axis, positive)
            self.set_status(f"Moving {label} by {step:g} mm.")
            def wait_and_continue():
                error = None
                try:
                    self.controller.wait_until_stopped()
                except Exception as exc:
                    error = exc
                self.keyboard_move_finished_signal.emit(error)
            threading.Thread(target=wait_and_continue, daemon=True).start()
        except Exception as exc:
            self.keyboard_move_finished_signal.emit(exc)

    def _keyboard_move_finished(self, error) -> None:
        self._estimated_move = None
        auto_stop_triggered = self.controller.consume_auto_stop_triggered()
        if auto_stop_triggered:
            # The movement worker has already reconciled the stopped count;
            # discard every remaining keyboard leg and restore Auto-Stop mode.
            with self._keyboard_move_lock:
                self._keyboard_move_cancelled = True
                self._keyboard_move_queue.clear()
            self._handle_auto_stop_trigger(self.controller.drive)
            error = None
        if error is not None:
            self.event_log.write("movement.keyboard_failed", error=str(error))
        else:
            self.event_log.write("movement.keyboard_finished")
        with self._keyboard_move_lock:
            cancelled = self._keyboard_move_cancelled
            resume_after_cancel = self._keyboard_move_resume_after_cancel
            if cancelled and not resume_after_cancel:
                self._keyboard_move_queue.clear()
        if error is not None:
            self.set_status(f"Movement stopped with an error: {error}")
            with self._keyboard_move_lock:
                self._keyboard_move_active = False
                self._keyboard_move_current_axis = None
                self._keyboard_move_queue.clear()
                self._keyboard_move_cancelled = False
                self._keyboard_move_resume_after_cancel = False
            return
        try:
            self.refresh_live_position()
        except Exception:
            pass
        if cancelled:
            with self._keyboard_move_lock:
                self._keyboard_move_active = False
                self._keyboard_move_current_axis = None
                self._keyboard_move_cancelled = False
                self._keyboard_move_resume_after_cancel = False
            if resume_after_cancel:
                self.set_status("Movement stopped and position updated; continuing in the new direction.")
                self._keyboard_move_finished_after_idle()
            else:
                self.set_status("Movement stopped; pending moves cancelled.")
            return
        if self._keyboard_move_queue:
            try:
                if self.controller.is_hardware_moving():
                    QTimer.singleShot(100, self._keyboard_move_finished_after_idle)
                    return
            except Exception as exc:
                self.set_status(f"Could not confirm that the controller is idle: {exc}")
                with self._keyboard_move_lock:
                    self._keyboard_move_active = False
                    self._keyboard_move_queue.clear()
                return
        with self._keyboard_move_lock:
            self._keyboard_move_active = False
            self._keyboard_move_current_axis = None
        self._start_next_keyboard_move()

    def _keyboard_move_finished_after_idle(self) -> None:
        try:
            if self.controller.has_active_motion() or self.controller.is_hardware_moving():
                QTimer.singleShot(100, self._keyboard_move_finished_after_idle)
                return
        except Exception as exc:
            self.set_status(f"Could not confirm that the controller is idle: {exc}")
            with self._keyboard_move_lock:
                self._keyboard_move_queue.clear()
                self._keyboard_move_active = False
            return
        with self._keyboard_move_lock:
            self._keyboard_move_active = False
            self._keyboard_move_current_axis = None
        self._start_next_keyboard_move()

    def cancel_keyboard_move_queue(self) -> None:
        with self._keyboard_move_lock:
            already_stopping = self._keyboard_move_cancelled
            self._keyboard_move_cancelled = True
            self._keyboard_move_resume_after_cancel = False
            self._keyboard_move_queue.clear()
            active = self._keyboard_move_active
        if active and already_stopping:
            self.set_status("Movement Stop is already in progress.")
            return
        if not active:
            with self._keyboard_move_lock:
                self._keyboard_move_cancelled = False
                self._keyboard_move_resume_after_cancel = False
            self.set_status("Pending moves cancelled.")
        else:
            self.set_status("Stopping movement and cancelling pending moves…")
            def stop_current_move():
                try:
                    self.controller.stop()
                except Exception as exc:
                    self.status_signal.emit(f"Movement Stop failed: {exc}")
            threading.Thread(target=stop_current_move, daemon=True).start()

    def prepare_keyboard_move_sequence(self, queued_moves) -> None:
        """Prepare calibrated count state once before the first queued move."""
        if self._keyboard_move_active:
            return
        drive = self.controller._require()
        if drive.is_moving():
            raise StereoDriveError("Controller reports movement; wait for it to stop before starting a keyboard sequence.")
        self.controller.prepare_motion()
        drive.position()
        # Validate every same-axis accumulated target before moving. Different
        # axes are applied serially and therefore each preflight sees fresh state.
        positions = {a: p for a, p in zip(("AP", "ML", "DV"), self.get_gui_position())}
        targets = []
        for move in queued_moves:
            axis, positive, _label, step = move
            positions[axis] += step if positive else -step
            target_axis = self._bregma_to_axis(tuple(positions.values())) if self.coordinate_mode == "bregma" else tuple(positions.values())
            targets.append(target_axis)
        self.controller.validate_axis_path(targets)

    def set_nudge_all_sites_active(self, active: bool) -> None:
        """Toggle AP/ML shortcuts between manipulator movement and site translation."""
        if active and not self.injection_sites:
            QMessageBox.information(self, "Nudge All Sites", "Add or load injection sites before enabling this mode.")
            self.nudge_all_sites_btn.blockSignals(True)
            self.nudge_all_sites_btn.setChecked(False)
            self.nudge_all_sites_btn.blockSignals(False)
            return
        if active and self._motion_is_active():
            QMessageBox.warning(self, "Nudge All Sites", "Wait for the current operation to finish first.")
            self.nudge_all_sites_btn.blockSignals(True)
            self.nudge_all_sites_btn.setChecked(False)
            self.nudge_all_sites_btn.blockSignals(False)
            return
        if active and self.add_sites_on_map_checkbox.isChecked():
            self.add_sites_on_map_checkbox.setChecked(False)
        self.nudge_all_sites_active = active
        if active:
            controls = [
                widget for widget in self.injection_controls_panel.findChildren(QWidget)
                if isinstance(widget, (QAbstractButton, QComboBox, QLineEdit, QDoubleSpinBox, QSpinBox, QListWidget))
                and widget is not self.nudge_all_sites_btn
            ]
            if hasattr(self, "add_sites_on_map_checkbox"):
                controls.append(self.add_sites_on_map_checkbox)
            if self._nudge_mode_saved_enabled is None:
                self._nudge_mode_saved_enabled = {widget: widget.isEnabled() for widget in controls}
            for widget in controls:
                widget.setEnabled(False)
            self.nudge_all_sites_btn.setEnabled(True)
            self.nudge_all_sites_btn.setText("Disable Nudge of Sites")
            self.injection_sites_view.mode_label = "Nudge Sites Mode"
        else:
            if self._nudge_mode_saved_enabled is not None:
                for widget, was_enabled in self._nudge_mode_saved_enabled.items():
                    widget.setEnabled(was_enabled)
            self._nudge_mode_saved_enabled = None
            self.nudge_all_sites_btn.setText("Nudge All Sites")
            self.injection_sites_view.mode_label = ""
        self.nudge_all_sites_btn.setProperty("variant", "quick-green" if active else None)
        self.nudge_all_sites_btn.style().unpolish(self.nudge_all_sites_btn)
        self.nudge_all_sites_btn.style().polish(self.nudge_all_sites_btn)
        self.injection_sites_view.update()
        if active:
            self.set_status(
                "Nudge All Sites enabled: AP/ML arrows shift all sites; the manipulator will not move."
            )
        else:
            self.set_status("Nudge All Sites disabled: AP/ML arrows move the manipulator.")

    def nudge_all_injection_sites(self, axis: str, positive: bool, label: str) -> None:
        if self._motion_is_active():
            return
        if not self.injection_sites:
            self.set_status("No injection sites to nudge.")
            return
        shift_mm = self.move_speed_step_mm if positive else -self.move_speed_step_mm
        for site in self.injection_sites:
            if axis == "AP":
                site.ap += shift_mm
            elif axis == "ML":
                site.ml += shift_mm
            # A translated site no longer has a confirmed surface coordinate.
            site.dv = None
            site.generated = True
        self.refresh_injection_sites_list()
        self.set_status(
            f"Nudged all {len(self.injection_sites)} injection sites {label} by "
            f"{self.move_speed_step_mm:g} mm; all now require validation."
        )

    def update_manual_volume_label(self) -> None:
        try:
            volume_index = INJECTION_VOLUME_OPTIONS_NL.index(self.manual_injection_volume_nl)
        except ValueError:
            volume_index = 0
        ratio = volume_index / max(1, len(INJECTION_VOLUME_OPTIONS_NL) - 1)
        red = int(37 + ratio * 183)
        green = int(99 - ratio * 61)
        blue = int(235 - ratio * 197)
        color = f"#{red:02x}{green:02x}{blue:02x}"
        self.manual_volume_label.setText(f"{self.manual_injection_volume_nl} nl")
        self.manual_volume_label.setStyleSheet(f"color: {color}; font-weight: 700;")
        if self.manual_volume_combo.currentData() != self.manual_injection_volume_nl:
            index = self.manual_volume_combo.findData(self.manual_injection_volume_nl)
            if index >= 0:
                self.manual_volume_combo.blockSignals(True)
                self.manual_volume_combo.setCurrentIndex(index)
                self.manual_volume_combo.blockSignals(False)

    def update_injection_rate_label(self) -> None:
        volume_nl = self._rounded_single_injection_volume()
        settings = self._injection_protocol_settings()
        duration_s = self._main_injection_duration_s(settings)
        self.injection_rate_label.setText(
            f"Main volume = {volume_nl} nl; estimated delivery duration = {duration_s:.1f} s"
        )
        self.refresh_injection_sequence_summary()

    def round_single_injection_volume_up(self) -> None:
        self._set_number_edit(self.single_injection_volume_nl, self._rounded_single_injection_volume())

    def round_test_volume_to_supported(self) -> None:
        self._set_number_edit(
            self.block_test_volume_nl,
            self._nearest_supported_injection_volume(self._line_int(self.block_test_volume_nl, 20, 10, 2000)),
        )

    def on_manual_volume_combo_changed(self) -> None:
        value = self.manual_volume_combo.currentData()
        if value is not None:
            self.manual_injection_volume_nl = int(value)
            self.update_manual_volume_label()

    def adjust_manual_injection_volume(self, direction: int) -> None:
        current_index = INJECTION_VOLUME_OPTIONS_NL.index(self.manual_injection_volume_nl)
        next_index = max(0, min(len(INJECTION_VOLUME_OPTIONS_NL) - 1, current_index + direction))
        self.manual_injection_volume_nl = INJECTION_VOLUME_OPTIONS_NL[next_index]
        self.update_manual_volume_label()
        self.set_status(f"Manual injection volume set to {self.manual_injection_volume_nl} nl")

    def manual_syringe_step(self, up: bool) -> None:
        if getattr(self.controller,"direct_api",False):
            self._queue_manual_syringe_step(up)
            return
        if not self._require_idle("Syringe"):
            return
        try:
            self.ensure_syringe_move_allowed(self.manual_injection_volume_nl, up)
            self.controller.syringe_step(f"{self.manual_injection_volume_nl} nl", up=up)
            self.adjust_tracked_syringe_position(self.manual_injection_volume_nl if up else -self.manual_injection_volume_nl)
            direction = "up" if up else "down"
            self.set_status(f"Syringe step {direction}: {self.manual_injection_volume_nl} nl")
        except Exception as exc:
            QMessageBox.warning(self, "Injectomate", str(exc))

    def _queue_manual_syringe_step(self, up: bool) -> None:
        volume = int(self.manual_injection_volume_nl)
        with self._manual_syringe_queue_lock:
            active = self._manual_syringe_queue_active
        if not active and not self._require_idle("Syringe"):
            return
        try:
            self.controller.syringe_volume_steps(volume,up)
            if not active:
                self.ensure_syringe_move_allowed(volume,up)
                current = self.current_syringe_position()
                if current is None:
                    current = self.controller.read_injectomate_calibrate_scale_nl()
                    self.syringe_position_signal.emit(current)
                projected = float(current)
            else:
                with self._manual_syringe_queue_lock:
                    projected = float(self._manual_syringe_queue_projected_nl)
            delta = volume if up else -volume
            limits = self.controller._require().travel_limits["PISTON"]
            target = projected + delta
            if not limits[0] - 1e-7 <= target <= limits[1] + 1e-7:
                direction = "up" if up else "down"
                raise StereoDriveError(
                    f"Queued {direction} pulse of {volume} nL would exceed the configured "
                    f"piston range {limits[0]:g}–{limits[1]:g} nL from projected position {projected:g} nL."
                )
            with self._manual_syringe_queue_lock:
                if not self._manual_syringe_queue_active:
                    self.controller.prepare_motion()
                self._manual_syringe_queue.append((volume, bool(up)))
                self._manual_syringe_queue_projected_nl = target
                if not self._manual_syringe_queue_active:
                    self._manual_syringe_queue_active = True
                    self._manual_syringe_queue_cancelled = False
                    self.injection_stop_requested.clear()
                    self._manual_syringe_thread = threading.Thread(
                        target=self._run_manual_syringe_queue,daemon=True)
                    self._manual_syringe_thread.start()
                pending = len(self._manual_syringe_queue) + (1 if self._manual_syringe_active_step else 0)
            self.set_status(f"Queued syringe pulse: {'up' if up else 'down'} {volume} nL ({pending} pending).")
        except Exception as exc:
            QMessageBox.warning(self,"Injectomate",str(exc))

    def _run_manual_syringe_queue(self) -> None:
        error = None
        completed = 0
        try:
            while True:
                with self._manual_syringe_queue_lock:
                    if self._manual_syringe_queue_cancelled or not self._manual_syringe_queue:
                        break
                    volume, up = self._manual_syringe_queue.pop(0)
                    self._manual_syringe_active_step = (volume,up)
                with self._manual_syringe_queue_lock:
                    if self._manual_syringe_queue_cancelled:
                        break
                self.ensure_syringe_move_allowed(volume,up)
                self.controller.syringe_step(
                    f"{volume} nl",up=up,asynchronous=False,
                    on_completed=self.syringe_position_signal.emit)
                completed += 1
                with self._manual_syringe_queue_lock:
                    self._manual_syringe_active_step = None
        except Exception as exc:
            error = exc
        finally:
            with self._manual_syringe_queue_lock:
                cancelled = self._manual_syringe_queue_cancelled
                self._manual_syringe_queue.clear()
                self._manual_syringe_active_step = None
                self._manual_syringe_queue_active = False
                self._manual_syringe_queue_projected_nl = None
                self._manual_syringe_queue_cancelled = False
            self.manual_syringe_queue_finished_signal.emit(
                dict(error=error,cancelled=cancelled,completed=completed))

    def _manual_syringe_queue_finished(self, result) -> None:
        if result.get("cancelled"):
            self.set_status(f"Syringe pulse queue cancelled after {result.get('completed',0)} completed pulse(s); stopped position refreshed.")
        elif result.get("error") is not None:
            self.set_status(f"Syringe pulse queue stopped after {result.get('completed',0)} completed pulse(s): {result['error']}")
        else:
            self.set_status(f"Syringe pulse queue complete: {result.get('completed',0)} pulse(s).")

    def set_syringe_position(self, value_nl: object) -> None:
        with self.syringe_position_lock:
            if value_nl is None:
                self.syringe_position_nl = None
            else:
                self.syringe_position_nl = max(0.0, float(value_nl))
            position_nl = self.syringe_position_nl
        if not hasattr(self, "syringe_position_label") or not hasattr(self, "plunger_gauge"):
            return
        if position_nl is None:
            self.syringe_position_label.setText("Syringe position = -- nl")
            self.plunger_gauge.set_position(None)
        else:
            self.syringe_position_label.setText(f"Syringe position = {position_nl:.1f} nl")
            self.plunger_gauge.set_position(position_nl)

    def adjust_tracked_syringe_position(self, delta_nl: float) -> None:
        with self.syringe_position_lock:
            if self.syringe_position_nl is None:
                return
            self.syringe_position_nl = max(SYRINGE_MIN_NL, min(SYRINGE_MAX_NL, self.syringe_position_nl + delta_nl))
            position_nl = self.syringe_position_nl
        self.syringe_position_signal.emit(position_nl)

    def current_syringe_position(self) -> float | None:
        with self.syringe_position_lock:
            return self.syringe_position_nl

    def syringe_limit_message(self, requested_nl: float, up: bool, position_nl: float) -> str | None:
        max_possible_nl = (SYRINGE_MAX_NL - position_nl) if up else (position_nl - SYRINGE_MIN_NL)
        if requested_nl <= max_possible_nl + 1e-6:
            return None
        direction = "up" if up else "down"
        limit = SYRINGE_MAX_NL if up else SYRINGE_MIN_NL
        return (
            f"Requested syringe step {direction} of {requested_nl:.0f} nl would exceed the "
            f"{limit:.0f} nl limit from current position {position_nl:.1f} nl.\n\n"
            f"Maximum movement {direction}: {max(0.0, max_possible_nl):.1f} nl."
        )

    def ensure_syringe_move_allowed(self, requested_nl: float, up: bool) -> None:
        if getattr(self.controller,"pulsed_protocol",False):
            self.controller.validate_piston_steps(self.controller.syringe_volume_steps(requested_nl,up))
            return
        position_nl = self.current_syringe_position()
        if position_nl is None:
            self.sync_syringe_position_before_injection()
            position_nl = self.current_syringe_position()
        if position_nl is None:
            raise StereoDriveError("Syringe position is unknown. Reconnect or verify the current piston position.")
        if not SYRINGE_MIN_NL <= position_nl <= SYRINGE_MAX_NL:
            raise StereoDriveError(
                f"Current syringe position {position_nl:.1f} nL is outside the allowed "
                f"{SYRINGE_MIN_NL:g}–{SYRINGE_MAX_NL:g} nL range. No syringe movement was requested."
            )
        message = self.syringe_limit_message(requested_nl, up, position_nl)
        if message:
            raise StereoDriveError(message)

    def ensure_total_syringe_capacity(self, requested_total_nl: float) -> None:
        position_nl = self.current_syringe_position()
        if position_nl is None:
            self.sync_syringe_position_before_injection()
            position_nl = self.current_syringe_position()
        if position_nl is None:
            raise StereoDriveError("Syringe position is unknown. Reconnect or verify the current piston position.")
        minimum = self.controller._require().travel_limits['PISTON'][0] if getattr(self.controller,"direct_api",False) else SYRINGE_MIN_NL
        remaining_capacity_nl = position_nl - minimum
        if requested_total_nl > remaining_capacity_nl + 1e-6:
            raise StereoDriveError(
                f"Requested injection sequence volume is {requested_total_nl:.0f} nl, "
                f"but current syringe position is {position_nl:.1f} nl and the {minimum:g} nl limit leaves "
                f"only {max(0.0, remaining_capacity_nl):.1f} nl available.\n\n"
                f"Maximum sequence volume possible: {max(0.0, remaining_capacity_nl):.1f} nl."
            )

    def show_syringe_limit_warning(self, message: str) -> None:
        QMessageBox.warning(self, "Syringe Limit", message)

    def update_syringe_position_from_scale(self) -> None:
        if self._motion_is_active():
            return
        self._start_syringe_position_scale_read()

    def _start_syringe_position_scale_read(self, wait_for_injection_thread: bool = False) -> None:
        def worker() -> None:
            if wait_for_injection_thread:
                deadline = time.monotonic() + 15.0
                while (
                    ((self.injection_thread is not None and self.injection_thread.is_alive())
                     or (self._manual_syringe_thread is not None and self._manual_syringe_thread.is_alive()))
                    and time.monotonic() < deadline
                ):
                    time.sleep(0.05)
            try:
                value_nl = self.controller.read_injectomate_calibrate_scale_nl()
                self.syringe_position_signal.emit(value_nl)
                self.status_signal.emit(f"Syringe position updated from scale: {value_nl:.3f} nl")
            except Exception as exc:
                self.status_signal.emit(f"Syringe position update failed: {exc}")

        threading.Thread(target=worker, daemon=True).start()

    def read_injectomate_scale(self) -> None:
        self.update_syringe_position_from_scale()

    def sync_syringe_position_before_injection(self) -> None:
        value_nl = self.controller.read_injectomate_calibrate_scale_nl()
        self.set_syringe_position(value_nl)
        self.set_status(f"Syringe position checked: {value_nl:.3f} nl")

    def track_injection_delivery(self, volume_nl: int) -> None:
        if getattr(self.controller,"pulsed_protocol",False):
            self.syringe_position_signal.emit(self.controller.read_injectomate_calibrate_scale_nl())
            return
        self.adjust_tracked_syringe_position(-volume_nl)

    def track_syringe_empty(self) -> None:
        self.set_syringe_position(SYRINGE_MIN_NL)

    def test_for_blockage(self) -> None:
        if not self._require_idle("Test Volume"):
            return
        try:
            volume_nl = self._nearest_supported_injection_volume(self._line_int(self.block_test_volume_nl, 20, 10, 2000))
            self._set_number_edit(self.block_test_volume_nl, volume_nl)
            while True:
                self.ensure_syringe_move_allowed(volume_nl, False)
                if getattr(self.controller,"direct_api",False):
                    def operation(cancel, progress):
                        def completed(value):
                            self.syringe_position_signal.emit(value)
                            progress(100, f"Test pulse complete; piston estimate {value:.1f} nL")
                        return self.controller.syringe_step(
                            f"{volume_nl} nl", up=False, stop_requested=cancel,
                            on_completed=completed,
                        )

                    result = self._run_direct_operation_with_progress(
                        "Blockage Test", f"Delivering {volume_nl} nL test pulse…", operation
                    )
                    if result is None:
                        return
                    self.set_syringe_position(result["PISTON"])
                    self.set_status(
                        f"Test pulse complete at {result['PISTON']:.1f} nL; confirm fluid flow visually."
                    )
                else:
                    self.controller.syringe_step(f"{volume_nl} nl", up=False)
                    self.track_injection_delivery(volume_nl)
                    self.set_status(f"Test pulse complete ({volume_nl} nL); confirm fluid flow visually.")

                blocked = QMessageBox.question(
                    self,
                    "Blockage Test",
                    "Did the test injection appear blocked?",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No,
                ) == QMessageBox.Yes
                if not blocked:
                    return
                repeat = QMessageBox.question(
                    self,
                    "Repeat Blockage Test",
                    f"The test appeared blocked. Run another {volume_nl} nL test?",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No,
                )
                if repeat != QMessageBox.Yes:
                    return
        except Exception as exc:
            QMessageBox.warning(self, "Injectomate", str(exc))

    def empty_syringe(self) -> None:
        if getattr(self.controller,"direct_api",False):
            self._direct_syringe_limit(False)
            return
        if not self._require_idle("Empty Syringe"):
            return
        try:
            position_nl = self.current_syringe_position()
            if position_nl is None:
                self.sync_syringe_position_before_injection()
                position_nl = self.current_syringe_position()
            if position_nl is None or not SYRINGE_MIN_NL <= position_nl <= SYRINGE_MAX_NL:
                raise StereoDriveError("Verify syringe position is within 500–4500 nL before emptying. No movement was requested.")
            self.controller.empty_syringe()
            self.track_syringe_empty()
            self.set_status(f"Emptying syringe to {SYRINGE_MIN_NL:g} nL")
        except Exception as exc:
            QMessageBox.critical(self, "Injectomate", str(exc))

    def fill_syringe(self) -> None:
        self._direct_syringe_limit(True)

    def goto_syringe_position(self) -> None:
        if not self._require_idle("Syringe Go To"):
            return
        target_nl = int(self.syringe_goto_target_nl.value())
        if target_nl % 10:
            QMessageBox.warning(self, "Syringe Go To", "Choose a 10 nL increment between 500 and 4500 nL.")
            return
        try:
            if getattr(self.controller, "direct_api", False):
                drive = self.controller._require()
                with self.controller.lock:
                    if self.controller.busy:
                        raise StereoDriveError("Controller busy")
                    drive.plan_piston_to(target_nl)
                start_nl = self.controller.read_injectomate_calibrate_scale_nl()

                def operation(cancel, progress):
                    def completed(value):
                        self.syringe_position_signal.emit(value)
                        progress(
                            min(100, int(abs(value - start_nl) / max(abs(target_nl - start_nl), 1) * 100)),
                            f"Verified piston {value:.1f} nL; requested {target_nl} nL",
                        )
                    return self.controller.goto_syringe_position(
                        target_nl, stop_requested=cancel, on_completed=completed
                    )

                result = self._run_direct_operation_with_progress(
                    "Syringe Go To", f"Moving syringe to {target_nl} nL…", operation
                )
                if result is not None:
                    actual_nl = float(result["PISTON"])
                    self.set_syringe_position(actual_nl)
                    self.set_status(f"Syringe at {actual_nl:.1f} nL")
            else:
                start_nl = self.controller.read_injectomate_calibrate_scale_nl()
                if not SYRINGE_MIN_NL <= start_nl <= SYRINGE_MAX_NL:
                    raise StereoDriveError("Current syringe position is outside the 500–4500 nL safe range.")
                if not SYRINGE_MIN_NL <= target_nl <= SYRINGE_MAX_NL or target_nl % 10:
                    raise StereoDriveError("Syringe target must be a 10 nL increment from 500 to 4500 nL.")
                self.controller.goto_syringe_position(target_nl)
                self.set_syringe_position(target_nl)
                self.set_status(f"Syringe moved to {target_nl} nL")
        except Exception as exc:
            QMessageBox.warning(self, "Syringe Go To", str(exc))

    def _direct_syringe_limit(self, fill):
        title = "Fill Syringe" if fill else "Empty Syringe"
        if not self._require_idle(title): return
        try:
            drive=self.controller._require()
            endpoint=drive.travel_limits['PISTON'][1 if fill else 0]
            with self.controller.lock:
                if self.controller.busy: raise StereoDriveError('Controller busy')
                drive.plan_piston_to(endpoint)
            start=self.controller.read_injectomate_calibrate_scale_nl()
            action = "fill" if fill else "empty"
            if QMessageBox.question(
                self,
                title,
                f"Do you want to {action} the syringe?",
                QMessageBox.Yes | QMessageBox.Cancel,
                QMessageBox.Cancel,
            ) != QMessageBox.Yes:
                return
            def operation(cancel,progress):
                def completed(value):
                    self.syringe_position_signal.emit(value)
                    progress(min(100,int(abs(value-start)/max(abs(endpoint-start),1)*100)),
                             f"Verified piston {value:.3f} nL; requested endpoint {endpoint:g} nL")
                return self.controller.syringe_to_limit(fill=fill,stop_requested=cancel,on_completed=completed)
            result=self._run_direct_operation_with_progress(title,"Moving piston with verified free steps…",operation)
            if result is not None:
                self.set_syringe_position(result['PISTON'])
                self.set_status(f"{title} complete: verified piston {result['PISTON']:.3f} nL (not measured fluid volume).")
        except Exception as exc:QMessageBox.warning(self,title,str(exc))

    def _run_direct_operation_with_progress(self,title,message,operation, *, motor_operation=True):
        """Own a cancellable serial operation, keeping all widget access on the GUI thread."""
        if not self._require_idle(title):return None
        if motor_operation:self.controller.prepare_motion()
        cancelled=threading.Event();result={};state=dict(percent=0,message=message)
        class OperationDialog(QDialog):
            def reject(self):request_cancel()
            def closeEvent(self,event):
                if thread.is_alive():request_cancel();event.ignore()
                else:super().closeEvent(event)
        dialog=OperationDialog(self);dialog.setWindowTitle(title)
        dialog.setWindowFlag(Qt.WindowCloseButtonHint,False)
        layout=QVBoxLayout(dialog);label=QLabel(message);label.setWordWrap(True);layout.addWidget(label)
        bar=QProgressBar();bar.setRange(0,100);layout.addWidget(bar)
        cancel=QPushButton("Cancel (Esc)");layout.addWidget(cancel)
        def request_cancel():
            cancelled.set();cancel.setEnabled(False)
            label.setText("Stopping; waiting for verified idle…" if motor_operation else "Cancelling update; waiting for the current Git command to finish…")
        cancel.clicked.connect(request_cancel)
        def progress(percent,text):state.update(percent=percent,message=text)
        def worker():
            try:result['value']=operation(cancelled.is_set,progress)
            except Exception as exc:
                result['error']=exc
                if motor_operation:
                    try:self.controller.stop()
                    except Exception as stop_exc:result['error']=stop_exc
        thread=threading.Thread(target=worker,daemon=True)
        self.direct_operation_thread=thread
        self.validation_move_active=True;self.validation_move_cancel_callback=request_cancel
        timer=QTimer(dialog)
        def poll():
            bar.setValue(state['percent'])
            if not cancelled.is_set():label.setText(state['message'])
            if motor_operation:
                try:self._set_validation_move_position(self.controller.get_current_axis_position())
                except Exception:
                    for view in (self.top_view,self.injection_sites_view):view.current_point=None;view.update()
            if not thread.is_alive():timer.stop();dialog.accept()
        timer.timeout.connect(poll);thread.start();timer.start(50)
        try:dialog.exec()
        finally:
            timer.stop();self.validation_move_active=False;self.validation_move_cancel_callback=None
            self.direct_operation_thread=None
        if cancelled.is_set():
            if motor_operation:
                self.controller.wait_until_stopped()
                if self.controller.error:raise StereoDriveError(self.controller.error)
            elif 'value' in result:return result['value']
            elif 'error' in result and not isinstance(result['error'],InterruptedError):raise result['error']
            self.set_status(f"{title} cancelled; no automatic reversal.")
            return None
        if 'error' in result:raise result['error']
        return result.get('value')

    def update_coordinate_mode_buttons(self) -> None:
        active = "background: #108a54; color: white; font-weight: 700;"
        inactive = ""
        self.axis_mode_btn.setStyleSheet(active if self.coordinate_mode == "axis" else inactive)
        self.bregma_mode_btn.setStyleSheet(active if self.coordinate_mode == "bregma" else inactive)
        # Anchors are physical reference points and may be recorded before a
        # craniotomy centre exists (for example when returning to a completed
        # craniotomy).  The centre is only required by craniotomy workflows,
        # not by the landmark registration controls.
        anchors_ready = self.bregma_axis is not None and self.lambda_axis is not None
        if hasattr(self, "set_anchor_btn"):
            self.set_anchor_btn.setEnabled(anchors_ready)
        if hasattr(self, "set_anchor2_btn"):
            self.set_anchor2_btn.setEnabled(anchors_ready)
        if hasattr(self, "at_anchor_btn"):
            self.at_anchor_btn.setEnabled(
                anchors_ready
                and self.anchor_bregma is not None
            )
        if hasattr(self, "at_anchor2_btn"):
            self.at_anchor2_btn.setEnabled(
                anchors_ready and self.anchor2_bregma is not None
            )
        if hasattr(self, "set_relative_coordinates_btn"):
            self.set_relative_coordinates_btn.setEnabled(True)

    def set_coordinate_mode(self, mode: str) -> None:
        if not self._require_idle("Coordinate Mode"):
            return
        if mode == "bregma" and self.bregma_axis is None:
            QMessageBox.information(self, "Bregma Coordinates", "Set Bregma in this GUI before using Bregma coordinates.")
            return
        self.coordinate_mode = mode
        self.update_coordinate_mode_buttons()
        self.top_view.set_coordinate_mode_bregma(mode == "bregma")
        self.injection_sites_view.set_coordinate_mode_bregma(mode == "bregma")
        self.refresh_live_position()
        self.redraw_views()
        self.set_status(f"Using {mode.title()} coordinates.")

    def _axis_to_bregma(self, axis_position: tuple[float, float, float]) -> tuple[float, float, float]:
        if self.bregma_axis is None:
            raise StereoDriveError("GUI Bregma has not been set.")
        dx = axis_position[0] - self.bregma_axis[0]
        dy = axis_position[1] - self.bregma_axis[1]
        theta = math.radians(self.bregma_yaw_deg)
        return (
            dx * math.cos(theta) + dy * math.sin(theta),
            -dx * math.sin(theta) + dy * math.cos(theta),
            axis_position[2] - self.bregma_axis[2],
        )

    def _bregma_to_axis(self, bregma_position: tuple[float, float, float]) -> tuple[float, float, float]:
        if self.bregma_axis is None:
            raise StereoDriveError("GUI Bregma has not been set.")
        theta = math.radians(self.bregma_yaw_deg)
        rotated = (
            bregma_position[0] * math.cos(theta) - bregma_position[1] * math.sin(theta),
            bregma_position[0] * math.sin(theta) + bregma_position[1] * math.cos(theta),
            bregma_position[2],
        )
        position = tuple(self.bregma_axis[index] + rotated[index] for index in range(3))
        if not all(math.isfinite(value) for value in position):
            raise StereoDriveError("Movement coordinates must be finite numbers.")
        return position

    def get_gui_position(self) -> tuple[float, float, float]:
        axis_position = self.controller.get_current_axis_position()
        if self.coordinate_mode == "bregma" and self.bregma_axis is not None:
            return self._axis_to_bregma(axis_position)
        return axis_position

    def goto_gui_position(
        self,
        ap: float,
        ml: float,
        dv: float,
        delay_seconds: float = 0.75,
        *,
        title: str = "Moving",
        message: str = "Moving to the requested position. Waiting for StereoDrive to report arrival…",
        show_progress: bool = False,
    ) -> bool:
        axis_position = self._bregma_to_axis((ap, ml, dv)) if self.coordinate_mode == "bregma" else (ap, ml, dv)
        if show_progress:
            if not self._move_to_axis_position_with_progress(axis_position, title=title, message=message, delay_seconds=delay_seconds):
                return False
        else:
            self.controller.goto_axis_position(*axis_position, delay_seconds=delay_seconds)
        return True

    def open_axis_position_target(self, axis: str) -> None:
        """Open a per-axis mm target prompt from the main position readout."""
        axis = axis.upper()
        if axis not in {"AP", "ML", "DV"} or self._keyboard_move_active or not self._require_idle("Move to Position"):
            return
        try:
            position = self.get_gui_position()
        except Exception as exc:
            QMessageBox.critical(self, "Current Position", str(exc))
            return

        index = {"AP": 0, "ML": 1, "DV": 2}[axis]
        dialog = QDialog(self)
        dialog.setWindowTitle(f"Move {axis} to Position")
        layout = QVBoxLayout(dialog)
        layout.addWidget(QLabel(f"Enter target {axis} position (mm):"))
        target_edit = QDoubleSpinBox()
        target_edit.setObjectName("mainTargetPosition" + axis)
        target_edit.setDecimals(3)
        target_edit.setRange(-100.0, 100.0)
        target_edit.setSingleStep(0.1)
        target_edit.setSuffix(" mm")
        target_edit.setValue(float(position[index]))
        layout.addWidget(target_edit)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("Go")
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return

        target = list(position)
        target[index] = float(target_edit.value())
        try:
            if self.goto_gui_position(
                *target,
                title=f"Moving {axis}",
                message=f"Moving {axis} to {target[index]:.3f} mm. Waiting for confirmed arrival…",
                show_progress=True,
            ):
                coordinate_name = "Bregma" if self.coordinate_mode == "bregma" else "Axis"
                self.set_status(f"Reached {coordinate_name} {axis} {target[index]:.3f} mm.")
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))

    def wait_for_gui_position(self, ap: float, ml: float, dv: float, **kwargs) -> None:
        axis_position = self._bregma_to_axis((ap, ml, dv)) if self.coordinate_mode == "bregma" else (ap, ml, dv)
        self.controller.wait_for_axis_position(*axis_position, **kwargs)

    def set_local_bregma(self) -> None:
        if not self._require_idle("Set Bregma"):
            return
        response = QMessageBox.warning(
            self,
            "Confirm Set Bregma",
            "Set the current physical position as the GUI Bregma origin? "
            "This changes all Bregma-based coordinates and clears the stored anchor.",
            QMessageBox.Yes | QMessageBox.Cancel,
            QMessageBox.Cancel,
        )
        if response != QMessageBox.Yes:
            return
        try:
            # GUI Bregma is deliberately independent of StereoDrive's native
            # Bregma reference. Preserve the mechanical Axis values and use
            # the current position only as this application's local origin.
            self.bregma_axis = self.controller.get_current_axis_position()
            self.bregma_yaw_deg = 0.0
            self.anchor_axis = None
            self.anchor_bregma = None
            self.anchor2_axis = None
            self.anchor2_bregma = None
            self.anchor_reference_axis = None
            self.anchor2_reference_axis = None
            self.coordinate_mode = "bregma"
            self.update_coordinate_mode_buttons()
            self.top_view.set_coordinate_mode_bregma(True)
            self.injection_sites_view.set_coordinate_mode_bregma(True)
            self._save_general_settings()
            self.refresh_live_position()
            self._zoom_craniotomy_to_mid_range()
            # Do not open a modal Lambda prompt here.  A modal prompt blocks
            # keyboard shortcuts and motor controls, so the operator cannot
            # move to Lambda while the prompt is displayed.  Landmark steps
            # are deliberately independent: move to Lambda and press Set
            # Lambda when ready, then set the surgery centre and anchors when
            # those physical locations are available.
            self.set_status(
                "GUI Bregma set. Move to physical Lambda and press Set Lambda; "
                "set the surgery centre and anchors when ready."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Bregma Coordinates", str(exc))

    def open_anchor_setup_dialog(self, anchor_index: int = 1) -> None:
        if not self._require_idle("Set Anchor"):
            return
        dialog = QDialog(self)
        dialog.setWindowTitle(f"Set Anchor {anchor_index}")
        dialog.setProperty("allow_motor_shortcuts", True)
        dialog.setProperty("anchor_setup_dialog", True)
        layout = QVBoxLayout(dialog)
        instructions = QLabel(
            "Use the keyboard movement shortcuts to position the tool, or go to a saved location."
        )
        instructions.setWordWrap(True)
        layout.addWidget(instructions)

        button_row = QHBoxLayout()
        set_anchor_button = QPushButton(f"Set Current Position as Anchor {anchor_index}")
        goto_button = QPushButton("Go to Saved Location")
        cancel_button = QPushButton("Cancel")
        button_row.addWidget(set_anchor_button)
        button_row.addWidget(goto_button)
        button_row.addWidget(cancel_button)
        layout.addLayout(button_row)

        def record_anchor() -> None:
            if self._record_current_anchor(anchor_index):
                dialog.accept()

        set_anchor_button.clicked.connect(record_anchor)
        goto_button.clicked.connect(self.open_goto_dialog)
        cancel_button.clicked.connect(dialog.reject)
        previous_validation_modal_active = self.validation_modal_active
        self.validation_modal_active = True
        try:
            dialog.exec()
        finally:
            self.validation_modal_active = previous_validation_modal_active

    def set_relative_coordinates(self) -> None:
        if not self._require_idle("Set Relative Coordinates"):
            return
        response = QMessageBox.warning(
            self,
            "Replace Bregma Calibration?",
            "This will replace the current GUI Bregma calibration, if one is set. Existing Bregma-based craniotomy "
            "and injection targets will then resolve to different mechanical positions, and any saved "
            "anchor will keep its Bregma-relative coordinates. Continue?",
            QMessageBox.Yes | QMessageBox.Cancel,
            QMessageBox.Cancel,
        )
        if response != QMessageBox.Yes:
            return

        dialog = QDialog(self)
        dialog.setWindowTitle("Set Relative Coordinates")
        layout = QVBoxLayout(dialog)
        prompt = QLabel(
            "Enter the Bregma-relative AP, ML, and DV coordinates of the tool's current physical position."
        )
        prompt.setWordWrap(True)
        layout.addWidget(prompt)
        coordinates = {}
        grid = QGridLayout()
        for row, axis in enumerate(("AP", "ML", "DV")):
            edit = QDoubleSpinBox()
            edit.setDecimals(3)
            edit.setRange(-100.0, 100.0)
            edit.setSuffix(" mm")
            edit.setValue(0.0)
            coordinates[axis] = edit
            grid.addWidget(QLabel(axis), row, 0)
            grid.addWidget(edit, row, 1)
        layout.addLayout(grid)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("Review Coordinates")
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        if dialog.exec() != QDialog.Accepted:
            return

        requested = tuple(coordinates[axis].value() for axis in ("AP", "ML", "DV"))
        response = QMessageBox.warning(
            self,
            "Confirm New Bregma Coordinates?",
            "Set the current physical position to Bregma "
            f"AP {requested[0]:.3f}, ML {requested[1]:.3f}, DV {requested[2]:.3f} mm? "
            "This replaces the previous calibration and changes where saved Bregma-based targets "
            "resolve physically. Any saved anchor will keep its Bregma-relative coordinates.",
            QMessageBox.Yes | QMessageBox.Cancel,
            QMessageBox.Cancel,
        )
        if response != QMessageBox.Yes:
            return

        try:
            current_axis = tuple(self.controller.get_current_axis_position())
            preserved_anchor_bregma = self.anchor_bregma
            preserved_anchor2_bregma = self.anchor2_bregma
            if preserved_anchor_bregma is None and self.anchor_axis is not None and self.bregma_axis is not None:
                preserved_anchor_bregma = self._axis_to_bregma(self.anchor_axis)
            self.bregma_axis = tuple(current_axis[index] - requested[index] for index in range(3))
            self.bregma_yaw_deg = 0.0
            self.anchor_reference_axis = None
            self.anchor2_reference_axis = None
            # Lambda is defined relative to this GUI origin; a new Bregma
            # makes the prior Lambda measurement invalid until re-recorded.
            self.lambda_axis = None
            self.lambda_bregma = None
            if preserved_anchor_bregma is not None:
                self.anchor_bregma = tuple(preserved_anchor_bregma)
            if preserved_anchor2_bregma is not None:
                self.anchor2_bregma = tuple(preserved_anchor2_bregma)
            self._sync_anchor_axis_from_bregma()
            self.coordinate_mode = "bregma"
            self.update_coordinate_mode_buttons()
            self.top_view.set_coordinate_mode_bregma(True)
            self.injection_sites_view.set_coordinate_mode_bregma(True)
            self._save_general_settings()
            self._autosave_project_session()
            self._write_session_log()
            self.refresh_live_position()
            self.refresh_injection_sites_list()
            self.refresh_craniotomy_points_list()
            self._zoom_craniotomy_to_mid_range()
            self.set_status("Relative coordinates set.")
        except Exception as exc:
            QMessageBox.critical(self, "Set Relative Coordinates", str(exc))

    def set_anchor(self, anchor_index: int = 1) -> None:
        if self.bregma_axis is None or self.lambda_axis is None:
            QMessageBox.warning(self, "Set Anchor", "Set Bregma and Lambda before setting anchors.")
            return
        if not self._require_idle("Set Anchor"):
            return
        response = QMessageBox.warning(
            self,
            "Confirm Set Anchor",
            f"Store the current physical position as Anchor {anchor_index}? This replaces the selected anchor.",
            QMessageBox.Yes | QMessageBox.Cancel,
            QMessageBox.Cancel,
        )
        if response != QMessageBox.Yes:
            return
        self._record_current_anchor(anchor_index)

    def set_lambda(self) -> None:
        if not self._require_idle("Set Lambda"):
            return
        if self.bregma_axis is None:
            QMessageBox.information(self, "Set Lambda", "Set GUI Bregma before recording Lambda.")
            return
        response = QMessageBox.warning(
            self,
            "Confirm Set Lambda",
            "Store the current physical position as Lambda relative to the current GUI Bregma?",
            QMessageBox.Yes | QMessageBox.Cancel,
            QMessageBox.Cancel,
        )
        if response != QMessageBox.Yes:
            return
        try:
            self.lambda_axis = tuple(self.controller.get_current_axis_position())
            self.lambda_bregma = self._axis_to_bregma(self.lambda_axis)
            metrics = self._bregma_lambda_metrics()
            self._save_general_settings()
            self._autosave_project_session()
            self._write_session_log()
            if metrics:
                self.set_status(
                    f"Lambda set: distance {metrics['distance_mm']:.3f} mm, "
                    f"yaw {metrics['yaw_deg']:.2f}°, pitch {metrics['pitch_deg']:.2f}°."
                )
        except Exception as exc:
            QMessageBox.critical(self, "Set Lambda", str(exc))

    def _record_current_anchor(self, anchor_index: int = 1) -> bool:
        try:
            if self.bregma_axis is None:
                raise StereoDriveError("Set GUI Bregma before setting an anchor.")
            response = QMessageBox.question(
                self,
                "Confirm Anchor Position",
                "Confirm that the tool is touching the intended point in the dorsal-ventral (DV) direction. "
                f"Store this position as Anchor {anchor_index}?",
                QMessageBox.Yes | QMessageBox.Cancel,
                QMessageBox.Cancel,
            )
            if response != QMessageBox.Yes:
                return False
            current_axis = self.controller.get_current_axis_position()
            anchor_bregma = self._axis_to_bregma(current_axis)
            if anchor_index == 2:
                self.anchor2_bregma = anchor_bregma
                self.anchor2_reference_axis = tuple(current_axis)
            else:
                self.anchor_bregma = anchor_bregma
                self.anchor_reference_axis = tuple(current_axis)
            self._sync_anchor_axis_from_bregma()
            self.update_coordinate_mode_buttons()
            self._save_general_settings()
            self._autosave_project_session()
            self._write_session_log()
            self._zoom_craniotomy_to_mid_range()
            self.set_status(
                f"Anchor {anchor_index} set at Bregma [{anchor_bregma[0]:.2f}, {anchor_bregma[1]:.2f}, {anchor_bregma[2]:.2f}]."
            )
            return True
        except Exception as exc:
            QMessageBox.critical(self, "Anchor", str(exc))
            return False

    def at_anchor(self, anchor_index: int = 1) -> None:
        if not self._require_idle("At Anchor"):
            return
        try:
            anchor_bregma = self.anchor2_bregma if anchor_index == 2 else self.anchor_bregma
            if self.bregma_axis is None or anchor_bregma is None:
                raise StereoDriveError(f"Set Bregma and Set Anchor {anchor_index} before using At Anchor.")
            response = QMessageBox.warning(
                self,
                f"Recalibrate Bregma from Anchor {anchor_index}?",
                f"This recalibrates the GUI Bregma origin using the current position and Anchor {anchor_index}. "
                "The craniotomy, injection-site, and position displays will update to the recalibrated Bregma coordinates.",
                QMessageBox.Yes | QMessageBox.Cancel,
                QMessageBox.Cancel,
            )
            if response != QMessageBox.Yes:
                return
            current_anchor_axis = self.controller.get_current_axis_position()
            if anchor_index == 2:
                self.anchor2_reference_axis = tuple(current_anchor_axis)
            else:
                self.anchor_reference_axis = tuple(current_anchor_axis)
            if self.anchor_bregma and self.anchor2_bregma and self.anchor_reference_axis and self.anchor2_reference_axis:
                self._apply_two_anchor_registration()
            else:
                self.bregma_axis = tuple(
                    current_anchor_axis[index] - anchor_bregma[index] for index in range(3)
                )
            self._sync_anchor_axis_from_bregma()
            self.coordinate_mode = "bregma"
            self.update_coordinate_mode_buttons()
            self.top_view.set_coordinate_mode_bregma(True)
            self.injection_sites_view.set_coordinate_mode_bregma(True)
            self._save_general_settings()
            current_ap, current_ml, current_dv = self._axis_to_bregma(current_anchor_axis)
            self.current_ap_label.setText(f"{current_ap:.2f}")
            self.current_ml_label.setText(f"{current_ml:.2f}")
            self.current_dv_label.setText(f"{current_dv:.2f}")
            self.refresh_injection_sites_list()
            self._zoom_craniotomy_to_mid_range(current_point=(current_ml, current_ap))
            self.set_status(f"Bregma recalibrated from Anchor {anchor_index}.")
        except Exception as exc:
            QMessageBox.critical(self, "At Anchor", str(exc))

    def set_current_location_to_bregma(self) -> None:
        self.set_local_bregma()

    def activate_stereodrive_drill(self) -> None:
        if not self._require_idle("Drill"):
            return
        try:
            self.controller.prepare_motion()
            currently_on = bool(self.controller.reported_drill_state())
            enabled = not currently_on
            self.controller.set_drill_power(enabled, asynchronous=True)
        except Exception as exc:
            self.set_status(f"Drill command failed: {exc}")

    def _ensure_drill_on_for_drilling(self) -> bool:
        """Require reported drill power before starting any drilling operation."""
        try:
            if bool(self.controller.reported_drill_state()):
                return True
        except Exception as exc:
            QMessageBox.warning(
                self,
                "Drill State Unavailable",
                f"Could not verify whether the drill is on, so drilling will not start.\n\n{exc}",
            )
            return False

        prompt = QMessageBox(self)
        prompt.setWindowTitle("Drill Is Off")
        prompt.setText("The drill is currently reported as OFF. Would you like to turn it on now?")
        yes_button = prompt.addButton("Yes", QMessageBox.AcceptRole)
        prompt.addButton("No", QMessageBox.RejectRole)
        prompt.setDefaultButton(yes_button)
        prompt.exec()
        if prompt.clickedButton() is not yes_button:
            self.set_status("Drilling not started; the drill is off.")
            return False

        try:
            self.controller.prepare_motion()
            self.controller.set_drill_power(True)
            if not bool(self.controller.reported_drill_state()):
                raise StereoDriveError("The controller did not confirm that drill power is ON.")
            self.set_status("Drill power is ON and confirmed.")
            return True
        except Exception as exc:
            from stereodrive_api.api import DrillStartBlockedByAutoStop
            if (isinstance(exc, DrillStartBlockedByAutoStop)
                    or isinstance(exc.__cause__, DrillStartBlockedByAutoStop)
                    or "Drill reports Auto-Stop state 02" in str(exc)):
                self.set_status("Auto-Stop triggered.")
                QMessageBox.warning(
                    self,
                    "Auto-Stop triggered",
                    f"{exc}\n\nThe drill remains off. Clear the condition and use Reset Auto-Stop before trying again, "
                    "or explicitly turn Auto-Stop off in the Drill Hole tab.",
                )
                return False
            QMessageBox.warning(
                self,
                "Could Not Turn On Drill",
                f"The drill did not reach a confirmed ON state. Drilling will not start.\n\n{exc}",
            )
            return False

    def goto_home(self) -> None:
        # Home is a mechanical Axis safety position, not GUI Bregma and not
        # a user-editable saved landmark.  Clamp the requested AP=65 target
        # to the configured rail limit when a particular setup is shorter.
        requested = (65.0, 5.0, 5.0)
        from stereodrive_api.limits import DEFAULT_LIMITS
        limits = self.direct_control_settings.get("travel_limits", DEFAULT_LIMITS)
        target = tuple(
            max(float(limits.get(axis, (float("-inf"), float("inf")))[0]),
                min(float(limits.get(axis, (float("-inf"), float("inf")))[1]), requested[index]))
            for index, axis in enumerate(("AP", "ML", "DV"))
        )
        try:
            if self._move_to_axis_position_with_progress(
                target, title="Moving to Home",
                message="Moving to the mechanical Axis Home position. Waiting for confirmed arrival…",
            ):
                self.set_status(
                    f"Reached Home: Axis AP {target[0]:.2f}, ML {target[1]:.2f}, DV {target[2]:.2f} mm."
                )
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))

    def goto_work(self) -> None:
        if self.bregma_axis is None:
            QMessageBox.warning(
                self,
                "Work Position",
                "Set Bregma before going to Work. Work is fixed at Bregma-relative "
                "AP 0.000, ML 0.000, DV -10.000 mm.",
            )
            return
        try:
            target = self._bregma_to_axis((0.0, 0.0, -10.0))
            if self._move_to_axis_position_with_progress(
                target,
                title="Moving to Work",
                message="Moving to the fixed Bregma-relative Work position. Waiting for confirmed arrival…",
            ):
                self.set_status("Reached Work: Bregma AP 0.00, ML 0.00, DV -10.00 mm.")
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))

    def _goto_persistent_axis_location(self, name: str) -> None:
        target = getattr(self, f"{name}_axis")
        if target is None:
            QMessageBox.information(self, f"{name.title()} Position", f"Use Set {name.title()} in Options to save this position first.")
            return
        try:
            if self._move_to_axis_position_with_progress(
                target,
                title=f"Moving to {name.title()}",
                message=f"Moving to saved {name.title()} Axis position. Waiting for confirmed arrival…",
            ):
                self.set_status(f"Reached {name.title()}: Axis AP {target[0]:.2f}, ML {target[1]:.2f}, DV {target[2]:.2f} mm.")
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))

    def set_persistent_axis_location(self, name: str) -> None:
        if name == "work":
            QMessageBox.information(
                self,
                "Work Position",
                "Work is fixed at Bregma-relative AP 0.000, ML 0.000, DV -10.000 mm.",
            )
            return
        if not self._require_idle(f"Set {name.title()}"):
            return
        previous = getattr(self, f"{name}_axis")
        try:
            position = self.controller.get_current_axis_position()
            setattr(self, f"{name}_axis", position)
            self._save_general_settings()
            self._write_session_log()
            self._update_persistent_axis_location_labels()
            self.set_status(f"Saved {name.title()} permanently: Axis AP {position[0]:.2f}, ML {position[1]:.2f}, DV {position[2]:.2f} mm.")
        except Exception as exc:
            setattr(self, f"{name}_axis", previous)
            QMessageBox.warning(self, f"Set {name.title()}", str(exc))

    def _update_persistent_axis_location_labels(self) -> None:
        if hasattr(self, "home_axis_label"):
            self.home_axis_label.setText("Fixed mechanical Axis Home: AP 65, ML 5, DV 5 (clamped to rails)")
        for name in ("work",):
            if not hasattr(self, f"{name}_axis_label"):
                continue
            position = getattr(self, f"{name}_axis")
            text = "Not set" if position is None else f"Axis AP {position[0]:.3f}, ML {position[1]:.3f}, DV {position[2]:.3f} mm"
            getattr(self, f"{name}_axis_label").setText(text)

    def goto_bregma(self) -> None:
        try:
            if not self._move_to_axis_position_with_progress(
                self._bregma_to_axis((0.0, 0.0, 0.0)),
                title="Moving to Bregma",
                message="Moving to Bregma. Waiting for StereoDrive to report arrival…",
            ):
                return
            self.set_status("Reached GUI Bregma: AP 0.00, ML 0.00, DV 0.00.")
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))

    def open_goto_dialog(self) -> None:
        parent_modal = QApplication.activeModalWidget()
        from_anchor_setup = parent_modal is not None and parent_modal.property("anchor_setup_dialog")
        if not from_anchor_setup and not self._require_idle("Go to Position"):
            return
        try:
            axis_position = self.controller.get_current_axis_position()
            using_bregma = self.bregma_axis is not None
            current_ap, current_ml, current_dv = (
                self._axis_to_bregma(axis_position) if using_bregma else axis_position
            )
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))
            return

        dialog = QDialog(self)
        dialog.setWindowTitle("Go to Position")
        dialog.setProperty("allow_motor_shortcuts", True)
        layout = QGridLayout(dialog)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setHorizontalSpacing(8)
        layout.setVerticalSpacing(6)

        ap_box = self._position_spinbox(current_ap)
        ml_box = self._position_spinbox(current_ml)
        dv_box = self._position_spinbox(current_dv)
        lambda_metrics = self._bregma_lambda_metrics()
        scale_label = QLabel()
        scale_btn = QPushButton("Apply AP/ML cranial-scale suggestion")
        scale_btn.setEnabled(bool(lambda_metrics))
        if lambda_metrics:
            # The nominal adult mouse Bregma–Lambda reference is an explicit
            # 4.2 mm planning constant, not a measurement of this animal;
            # the measured distance is shown so the operator can review the
            # scale before applying it to an entered Bregma target.
            scale_factor = lambda_metrics["distance_mm"] / NOMINAL_BREGMA_LAMBDA_MM if lambda_metrics["distance_mm"] else 1.0
            scale_label.setText(
                f"Bregma–Lambda {lambda_metrics['distance_mm']:.3f} mm; "
                f"yaw {lambda_metrics['yaw_deg']:.2f}°, pitch {lambda_metrics['pitch_deg']:.2f}°. "
                f"Suggested AP/ML scale ×{scale_factor:.4f} (nominal {NOMINAL_BREGMA_LAMBDA_MM:.1f} mm)."
            )
            scale_btn.clicked.connect(lambda: (ap_box.setValue(ap_box.value() * scale_factor), ml_box.setValue(ml_box.value() * scale_factor)))
        else:
            scale_label.setText("Set Lambda to calculate cranial distance and AP/ML scaling suggestions.")
        scale_label.setWordWrap(True)

        saved_combo = QComboBox()
        name_edit = QLineEdit()
        save_location_btn = QPushButton("Save Position")
        delete_location_btn = QPushButton("Delete Saved Position")

        def populate_saved_positions(selected_name: str | None = None) -> None:
            saved_combo.blockSignals(True)
            saved_combo.clear()
            saved_combo.addItem("Saved positions…", None)
            for name in sorted(self.named_locations, key=str.casefold):
                saved_combo.addItem(name, name)
            if selected_name is not None:
                selected_index = saved_combo.findData(selected_name)
                if selected_index >= 0:
                    saved_combo.setCurrentIndex(selected_index)
            saved_combo.blockSignals(False)

        def load_saved_position(index: int) -> None:
            name = saved_combo.itemData(index)
            if not isinstance(name, str):
                return
            location = self.named_locations.get(name)
            if location is None:
                return
            name_edit.setText(name)
            ap_box.setValue(location.ap)
            ml_box.setValue(location.ml)
            dv_box.setValue(location.dv)

        def save_named_position() -> bool:
            if not using_bregma:
                QMessageBox.information(
                    dialog,
                    "Save Position",
                    "Set Bregma before saving named positions. Named positions are always stored in Bregma coordinates.",
                )
                return False
            name = name_edit.text().strip()
            if not name:
                QMessageBox.information(dialog, "Save Position", "Enter a name for this position.")
                return False
            if name in self.named_locations:
                response = QMessageBox.question(
                    dialog, "Replace Saved Position?",
                    f"Replace the saved Bregma position '{name}'?",
                    QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
                )
                if response != QMessageBox.Yes:
                    return False
            previous_location = self.named_locations.get(name)
            self.named_locations[name] = StoredLocation(ap_box.value(), ml_box.value(), dv_box.value())
            try:
                self._save_general_settings()
            except Exception as exc:
                if previous_location is None:
                    self.named_locations.pop(name, None)
                else:
                    self.named_locations[name] = previous_location
                QMessageBox.critical(dialog, "Save Position", f"Could not save this position: {exc}")
                return False
            populate_saved_positions(name)
            self._autosave_project_session()
            self.set_status(f"Saved Bregma position '{name}'.")
            return True

        def delete_named_position() -> None:
            name = saved_combo.currentData()
            if not isinstance(name, str) or name not in self.named_locations:
                QMessageBox.information(dialog, "Delete Saved Position", "Select a saved position to delete.")
                return
            deleted_location = self.named_locations.pop(name)
            try:
                self._save_general_settings()
            except Exception as exc:
                self.named_locations[name] = deleted_location
                QMessageBox.critical(dialog, "Delete Saved Position", f"Could not save the deletion: {exc}")
                return
            name_edit.clear()
            populate_saved_positions()
            self._autosave_project_session()
            self.set_status(f"Deleted saved Bregma position '{name}'.")

        populate_saved_positions()
        saved_combo.currentIndexChanged.connect(load_saved_position)
        save_location_btn.clicked.connect(save_named_position)
        delete_location_btn.clicked.connect(delete_named_position)

        coordinate_label = "Bregma" if using_bregma else "Axis (set Bregma to save named positions)"
        layout.addWidget(QLabel("Saved position"), 0, 0)
        layout.addWidget(saved_combo, 0, 1)
        layout.addWidget(QLabel("Name"), 1, 0)
        layout.addWidget(name_edit, 1, 1)
        location_buttons = QHBoxLayout()
        location_buttons.addWidget(save_location_btn)
        location_buttons.addWidget(delete_location_btn)
        layout.addLayout(location_buttons, 2, 0, 1, 2)
        layout.addWidget(QLabel(f"{coordinate_label} AP"), 3, 0)
        layout.addWidget(ap_box, 3, 1)
        layout.addWidget(QLabel(f"{coordinate_label} ML"), 4, 0)
        layout.addWidget(ml_box, 4, 1)
        layout.addWidget(QLabel(f"{coordinate_label} DV"), 5, 0)
        layout.addWidget(dv_box, 5, 1)
        layout.addWidget(scale_label, 6, 0, 1, 2)
        layout.addWidget(scale_btn, 7, 0, 1, 2)
        if not using_bregma:
            save_location_btn.setEnabled(False)
            delete_location_btn.setEnabled(False)
            saved_combo.setEnabled(False)
            name_edit.setEnabled(False)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons, 8, 0, 1, 2)

        previous_validation_modal_active = self.validation_modal_active
        self.validation_modal_active = True
        try:
            dialog_result = dialog.exec()
        finally:
            self.validation_modal_active = previous_validation_modal_active
        if dialog_result != QDialog.Accepted:
            return

        if not self._require_idle("Go to Position", allow_validation_dialog=from_anchor_setup):
            return

        ap = ap_box.value()
        ml = ml_box.value()
        dv = dv_box.value()
        # Applying the cranial scale is operator-reviewed at the point of
        # movement, rather than silently inferred from the dialog values.
        if using_bregma and lambda_metrics:
            scale_factor = lambda_metrics["distance_mm"] / NOMINAL_BREGMA_LAMBDA_MM if lambda_metrics["distance_mm"] else 1.0
            suggested_ap = ap * scale_factor
            suggested_ml = ml * scale_factor
            if not (math.isclose(ap, suggested_ap, abs_tol=0.0005) and
                    math.isclose(ml, suggested_ml, abs_tol=0.0005)):
                prompt = QMessageBox(dialog)
                prompt.setWindowTitle("Cranial scale suggestion")
                prompt.setText(
                    f"The measured Bregma–Lambda distance suggests scaled coordinates:\n\n"
                    f"Entered:   AP {ap:.3f}, ML {ml:.3f}, DV {dv:.3f} mm\n"
                    f"Suggested: AP {suggested_ap:.3f}, ML {suggested_ml:.3f}, DV {dv:.3f} mm\n\n"
                    "Which coordinates should be used?"
                )
                use_suggested = prompt.addButton("Use suggested", QMessageBox.AcceptRole)
                use_entered = prompt.addButton("Use entered", QMessageBox.DestructiveRole)
                cancel = prompt.addButton("Cancel", QMessageBox.RejectRole)
                prompt.setDefaultButton(use_entered)
                prompt.exec()
                if prompt.clickedButton() is cancel:
                    return
                if prompt.clickedButton() is use_suggested:
                    ap, ml = suggested_ap, suggested_ml
                    ap_box.setValue(ap)
                    ml_box.setValue(ml)
        # Go To is an immediate per-animal movement. Named positions are saved
        # only through the explicit Save Position button; moving to a new
        # coordinate must never prompt to persist it implicitly.
        try:
            if using_bregma:
                target_axis = self._bregma_to_axis((ap, ml, dv))
                if not self._move_to_axis_position_with_progress(
                    target_axis,
                    title="Moving to Position",
                    message="Moving to the requested Bregma position. Waiting for StereoDrive to report arrival…",
                    clearance_mm=1.0,
                    allow_validation_dialog=from_anchor_setup,
                ):
                    return
                self.set_status(f"Moved to Bregma AP {ap:.2f}, ML {ml:.2f}, DV {dv:.2f}.")
            else:
                if not self.goto_gui_position(
                    ap, ml, dv,
                    title="Moving to Position",
                    message="Moving to the requested position. Waiting for StereoDrive to report arrival…",
                    show_progress=True,
                ):
                    return
                self.set_status(f"Moved to Axis AP {ap:.2f}, ML {ml:.2f}, DV {dv:.2f}.")
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))

    def _position_spinbox(self, value: float) -> NumericLineEdit:
        return NumericLineEdit(value=value, minimum=-100.0, maximum=100.0)

    def start_axis_benchmark(self) -> None:
        if getattr(self.controller,"direct_api",False):
            self._start_direct_axis_benchmark()
            return
        if not self._require_idle("Benchmark"):
            return
        if self.benchmark_thread is not None and self.benchmark_thread.is_alive():
            QMessageBox.information(self, "Benchmark", "Benchmark is already running.")
            return
        reply = QMessageBox.question(
            self,
            "Benchmark Axis Moves",
            "This will move AP, ML, and DV out-and-back at several distances. Continue?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if reply != QMessageBox.Yes:
            return
        self.set_status("Running axis movement benchmark...")
        self.controller.prepare_motion()
        self.benchmark_thread = threading.Thread(target=self._run_axis_benchmark, daemon=True)
        self.benchmark_thread.start()

    def _start_direct_axis_benchmark(self):
        if not self._require_idle("Benchmark"):return
        dialog=QDialog(self);dialog.setWindowTitle("Supervised Axis Benchmark")
        layout=QVBoxLayout(dialog)
        warning=QLabel("Movement fault-test mode: drill OFF, pipette clear of specimen, complete out-and-back path clear, physical Stop accessible. AP, ML, and DV are enabled by default; deselect any axis or enter comma-separated step sizes. Every selected size is moved forward and then reversed through the normal USB movement path. Fault/Cancel stops without automatic return. Results measure verified motor counts and command time, not physical displacement.")
        warning.setWordWrap(True);layout.addWidget(warning)
        checks={}
        for axis in ('AP','ML','DV'):
            check=QCheckBox(axis);check.setChecked(True);checks[axis]=check;layout.addWidget(check)
        layout.addWidget(QLabel("Random amplitude range in mm (0 < min <= max <= 1)"))
        range_row=QHBoxLayout()
        minimum=QLineEdit('0.01');maximum=QLineEdit('0.01')
        range_row.addWidget(QLabel("Min"));range_row.addWidget(minimum);range_row.addWidget(QLabel("Max"));range_row.addWidget(maximum)
        layout.addLayout(range_row)
        layout.addWidget(QLabel("Random movements per selected axis"));moves=QSpinBox();moves.setRange(1,10000);moves.setValue(1);layout.addWidget(moves)
        layout.addWidget(QLabel("Sequence repetitions (max 10,000 total forward/reverse moves)"));repeats=QSpinBox();repeats.setRange(1,10000);repeats.setValue(1);layout.addWidget(repeats)
        buttons=QDialogButtonBox(QDialogButtonBox.Ok|QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("Run Benchmark")
        buttons.accepted.connect(dialog.accept);buttons.rejected.connect(dialog.reject);layout.addWidget(buttons)
        if dialog.exec()!=QDialog.Accepted:return
        try:
            axes=[axis for axis,check in checks.items() if check.isChecked()]
            amplitude_range=(float(minimum.text()),float(maximum.text()))
            move_count=moves.value()
            count=repeats.value()
            def operation(cancel,progress):
                return self.controller.benchmark_axis_moves(axes,repeats=count,stop_requested=cancel,
                    distance_range_mm=amplitude_range,moves_per_axis=move_count,
                    progress_callback=lambda i,total,axis,target:progress(int(i/total*100),f"{i}/{total}: verified {axis} {target:.4f} mm"))
            rows=self._run_direct_operation_with_progress("Axis Benchmark","Preflighting complete out-and-back path…",operation)
            if rows is not None:
                import csv,io
                output=io.StringIO();writer=csv.writer(output)
                columns=('axis','distance_mm','direction','repeat','start','target','end','achieved_mm','elapsed_s','mm_per_s','error_mm')
                writer.writerow(columns)
                writer.writerows([row[column] for column in columns] for row in rows)
                self.show_benchmark_results(output.getvalue())
        except Exception as exc:QMessageBox.warning(self,"Benchmark",str(exc))

    def _run_axis_benchmark(self) -> None:
        try:
            rows = self.controller.benchmark_axis_moves(
                axes=["AP", "ML", "DV"],
                distances_mm=[0.02, 0.05, 0.1, 0.2, 0.5, 1.0],
                repeats=3,
                tolerance=0.003,
            )
            lines = [
                "axis,distance_mm,direction,repeat,start,target,end,achieved_mm,elapsed_s,mm_per_s,error_mm"
            ]
            for row in rows:
                mm_per_s = row["mm_per_s"]
                lines.append(
                    ",".join(
                        [
                            str(row["axis"]),
                            f"{float(row['distance_mm']):.3f}",
                            str(row["direction"]),
                            str(row["repeat"]),
                            f"{float(row['start']):.4f}",
                            f"{float(row['target']):.4f}",
                            f"{float(row['end']):.4f}",
                            f"{float(row['achieved_mm']):.4f}",
                            f"{float(row['elapsed_s']):.4f}",
                            "" if mm_per_s is None else f"{float(mm_per_s):.5f}",
                            f"{float(row['error_mm']):.4f}",
                        ]
                    )
                )
            self.benchmark_finished_signal.emit("\n".join(lines))
        except Exception as exc:
            try:
                self.controller.stop()
                self.controller.wait_until_stopped()
            except Exception as stop_exc:
                self.status_signal.emit(f"Stop confirmation failed: {stop_exc}")
            self.benchmark_finished_signal.emit(f"Benchmark failed:\n{exc}")
        finally:
            self.benchmark_thread = None

    def show_benchmark_results(self, text: str) -> None:
        self.set_status("Axis movement benchmark complete.")
        dialog = QDialog(self)
        dialog.setWindowTitle("Axis Movement Benchmark")
        layout = QVBoxLayout(dialog)
        result_box = QPlainTextEdit()
        result_box.setPlainText(text)
        result_box.setReadOnly(True)
        result_box.setMinimumWidth(900)
        result_box.setMinimumHeight(500)
        layout.addWidget(result_box)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok)
        buttons.accepted.connect(dialog.accept)
        layout.addWidget(buttons)
        dialog.exec()

    def set_quick_location(self, slot: str) -> None:
        if not self._require_idle("Store Position"):
            return
        try:
            ap, ml, dv = self.get_bregma_position()
            self.quick_locations[slot] = StoredLocation(ap=ap, ml=ml, dv=dv)
            self.redraw_views()
            self._autosave_project_session()
            self.set_status(f"Stored location {slot}: AP {ap:.2f}, ML {ml:.2f}, DV {dv:.2f}.")
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))

    def goto_quick_location(self, slot: str) -> None:
        location = self.quick_locations.get(slot)
        if location is None:
            QMessageBox.information(self, "Stored Location", f"Location {slot} has not been set.")
            return
        try:
            if location.coordinate_system != "bregma":
                raise StereoDriveError("Re-save this older position: its coordinate reference was not recorded.")
            if not self._move_to_axis_position_with_progress(
                self._bregma_to_axis((location.ap, location.ml, location.dv)),
                delay_seconds=0.5,
                title=f"Moving to Location {slot}",
                message=f"Moving to stored location {slot}. Waiting for StereoDrive to report arrival…",
            ):
                return
            self.set_status(
                f"Reached location {slot}: AP {location.ap:.2f}, ML {location.ml:.2f}, DV {location.dv:.2f}."
            )
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))

    def _rounded_single_injection_volume(self) -> int:
        value = self._line_int(self.single_injection_volume_nl, 100, 10, 100000)
        return max(10, int(math.ceil(value / 10.0) * 10))

    def _nearest_supported_injection_volume(self, volume_nl: int) -> int:
        return min(INJECTION_VOLUME_OPTIONS_NL, key=lambda option: (abs(option - volume_nl), option))

    def _injection_step_plan(self, volume_nl: int) -> list[int]:
        remaining = volume_nl
        plan: list[int] = []
        for option in sorted(INJECTION_VOLUME_OPTIONS_NL, reverse=True):
            while remaining >= option:
                plan.append(option)
                remaining -= option
        if remaining > 0:
            plan.append(10)
        return plan

    def _main_injection_step_plan(self, volume_nl: int) -> list[int]:
        return [10] * max(1, int(math.ceil(volume_nl / 10.0)))

    def _injection_protocol_settings(self) -> InjectionProtocolSettings:
        volume_nl = self._rounded_single_injection_volume()
        insertion_rate_nl_min = max(self._line_float(self.insertion_injection_rate_nl_min, 100.0, 0.1, 100000.0), 0.1)
        main_rate_nl_min = max(self._line_float(self.main_injection_rate_nl_min, 100.0, 0.1, 100000.0), 0.1)
        injection_depth_mm = max(0.0, self._line_float(self.injection_depth_mm, 0.2, 0.0, 20.0))
        speed_um_s = max(self._line_float(self.insert_retract_speed_um_s, 20.0, 0.1, 10000.0), 0.1)
        overshoot_mm = max(0.0, self._line_float(self.movement_overshoot_mm, 0.05, 0.0, 10.0))
        pause_s = max(0.0, self._line_float(self.post_inject_pause_s, 5.0, 0.0, 3600.0))
        return InjectionProtocolSettings(
            main_volume_nl=volume_nl,
            insertion_rate_nl_min=insertion_rate_nl_min,
            main_rate_nl_min=main_rate_nl_min,
            injection_depth_mm=injection_depth_mm,
            insert_retract_speed_um_s=speed_um_s,
            overshoot_mm=overshoot_mm,
            post_inject_pause_s=pause_s,
        )

    def refresh_injection_sequence_summary(self) -> None:
        if not hasattr(self, "sequence_steps_list"):
            return
        settings = self._injection_protocol_settings()
        insertion_time_s, retract_time_s = self._insertion_retraction_times(settings)
        injection_duration_s = self._main_injection_duration_s(settings)
        site_count = len(self.injection_sites) or 1
        total_volume_nl, insertion_volume_nl, test_volume_total_nl = self._estimated_total_syringe_volume_nl(
            settings,
            site_count,
        )
        expected_duration_s = self._estimated_total_protocol_seconds(settings, site_count)
        self.sequence_steps_list.clear()
        steps = [
            (
                f"Total syringe volume required: {total_volume_nl:g} nl for {site_count} site(s) "
                f"(main {settings.main_volume_nl:g} nl/site + insertion {insertion_volume_nl:g} nl/site"
                + (f" + two blockage tests {test_volume_total_nl / site_count:g} nl/site)." if test_volume_total_nl else ").")
                + f" Expected timed protocol duration: {self._format_duration(expected_duration_s)} "
                "(excluding travel, command overhead and blockage-confirmation time; pulses can make this longer)."
            ),
            f"Move to {(self.validation_clearance_mm if getattr(self.controller,'pulsed_protocol',False) else 1.0):.3f} mm above the stored surface, then to the surface.",
            (
                f"Insert from surface to {settings.injection_depth_mm + settings.overshoot_mm:.3f} mm below surface at "
                f"{settings.insert_retract_speed_um_s:.1f} um/sec while injecting at "
                f"{settings.insertion_rate_nl_min:.1f} nl/min."
            ),
            f"Retract overshoot back to the target at {settings.insert_retract_speed_um_s:.1f} um/sec.",
        ]
        if getattr(self.controller,"pulsed_protocol",False) or injection_duration_s > insertion_time_s + retract_time_s + 0.05:
            steps.append(
                f"Continue injecting at target at {settings.main_rate_nl_min:.1f} nl/min "
                + (f"for {settings.main_volume_nl} nl MAIN pulses, in addition to rounded insertion pulses."
                   if getattr(self.controller,"pulsed_protocol",False) else f"until {settings.main_volume_nl} nl total is delivered.")
            )
        if settings.post_inject_pause_s > 0:
            steps.append(f"Pause at target for {settings.post_inject_pause_s:.1f} s.")
        steps.append(
            f"Retract to the stored surface at {settings.insert_retract_speed_um_s:.1f} um/sec, "
            "then move above the surface to the configured clearance."
        )
        if self.block_check.isChecked():
            steps.append(
                "Run the blockage test above the stored surface; only continue if confirmed not blocked, "
                "otherwise offer repeat tests; after a clear retest, optionally return and repeat that site."
            )
        for index, text in enumerate(steps, start=1):
            item = QListWidgetItem(f"{index}. {text}")
            self.sequence_steps_list.addItem(item)

    def _estimated_total_syringe_volume_nl(
        self,
        settings: InjectionProtocolSettings,
        site_count: int,
    ) -> tuple[float, float, float]:
        """Conservative preparation volume: main, insertion delivery, and two tests/site."""
        insertion_time_s, retract_time_s = self._insertion_retraction_times(settings)
        insertion_volume_nl = settings.insertion_rate_nl_min * (insertion_time_s + retract_time_s) / 60.0
        if getattr(self.controller,"pulsed_protocol",False):
            insertion_volume_nl=pulsed_protocol.insertion_volume(settings)
        test_volume_total_nl = 0.0
        if self.block_check.isChecked():
            test_volume_total_nl = 2.0 * self._rounded_test_volume() * site_count
        total_volume_nl = site_count * (settings.main_volume_nl + insertion_volume_nl) + test_volume_total_nl
        return total_volume_nl, insertion_volume_nl, test_volume_total_nl

    def _estimated_total_protocol_seconds(self, settings: InjectionProtocolSettings, site_count: int) -> float:
        """Timed portion only; positioning and user blockage decisions are not predictable."""
        speed_mm_s = max(settings.insert_retract_speed_um_s / 1000.0, 0.0001)
        return_time_s = settings.injection_depth_mm / speed_mm_s
        per_site_s = self._main_injection_duration_s(settings) + settings.post_inject_pause_s + return_time_s
        return max(0.0, site_count * per_site_s)

    def _sequence_step_indexes(self, settings: InjectionProtocolSettings, check_blocked: bool) -> dict[str, int]:
        indexes = {
            "approach": 0,
            "advance": 1,
            "retract": 2,
        }
        next_index = 3
        insertion_time_s, retract_time_s = self._insertion_retraction_times(settings)
        if getattr(self.controller,"pulsed_protocol",False) or self._main_injection_duration_s(settings) > insertion_time_s + retract_time_s + 0.05:
            indexes["main_injection"] = next_index
            next_index += 1
        if settings.post_inject_pause_s > 0:
            indexes["pause"] = next_index
            next_index += 1
        indexes["return"] = next_index
        next_index += 1
        if check_blocked:
            indexes["block"] = next_index
        if getattr(self.controller,"pulsed_protocol",False):
            indexes={k:v+1 for k,v in indexes.items()} # Total-volume summary occupies row zero.
        return indexes

    def add_injection_site(self) -> None:
        if not self._require_idle("Add Injection Site"):
            return
        try:
            self._require_project_coordinates("injection_sites")
            ap, ml, dv = self.get_bregma_position()
            self.injection_sites.append(InjectionSite(ap=ap, ml=ml, dv=dv, generated=False))
            self.refresh_injection_sites_list()
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))

    def set_add_sites_on_map(self, enabled: bool) -> None:
        if enabled:
            try:
                if not self._require_idle("Add Sites on Map"):
                    raise StereoDriveError("Finish the current operation before adding sites on the map.")
                self._require_project_coordinates("injection_sites")
            except Exception as exc:
                self.add_sites_on_map_checkbox.blockSignals(True)
                self.add_sites_on_map_checkbox.setChecked(False)
                self.add_sites_on_map_checkbox.blockSignals(False)
                self.injection_sites_view.set_add_site_mode(False)
                self.set_status(str(exc))
                return
        self.injection_sites_view.set_add_site_mode(enabled)
        self.set_status("Click the injection map to add sites, then Validate Sites to set their surfaces."
                        if enabled else "Map site adding disabled; double-click requests movement.")

    def add_injection_site_from_map(self, ml: float, ap: float) -> None:
        if not self.add_sites_on_map_checkbox.isChecked() or not self._require_idle("Add Injection Site"):
            return
        try:
            self._require_project_coordinates("injection_sites")
            if not math.isfinite(ap) or not math.isfinite(ml):
                raise StereoDriveError("Injection-site coordinates must be finite numbers.")
            if self.coordinate_mode == "axis":
                ap, ml, _ = self._axis_to_bregma((ap, ml, self.bregma_axis[2]))
            self.injection_sites.append(InjectionSite(ap=ap, ml=ml, dv=None, generated=True))
            self.refresh_injection_sites_list()
            self.injection_sites_list.setCurrentRow(len(self.injection_sites) - 1)
            self._autosave_project_session()
            self.set_status(f"Added unvalidated site {len(self.injection_sites)}: Bregma AP {ap:.2f}, ML {ml:.2f}. Run Validate Sites.")
        except Exception as exc:
            QMessageBox.warning(self, "Add Injection Site", str(exc))

    @staticmethod
    def _grid_config_label(config: dict[str, object]) -> str:
        return (
            f"{int(config['ap_count'])} AP × {int(config['ml_count'])} ML; "
            f"AP {float(config['ap_spacing_mm']):g} mm, ML {float(config['ml_spacing_mm']):g} mm"
        )

    def _refresh_injection_grid_recent_combo(self) -> None:
        if not hasattr(self, "injection_grid_recent_combo"):
            return
        combo = self.injection_grid_recent_combo
        combo.blockSignals(True)
        combo.clear()
        combo.addItem("Recently used…", None)
        for config in self.recent_injection_grid_configs:
            try:
                combo.addItem(self._grid_config_label(config), config)
            except (KeyError, TypeError, ValueError):
                continue
        combo.blockSignals(False)

    def _remember_injection_grid_config(self, config: dict[str, object]) -> None:
        keys = ("ap_count", "ml_count", "ap_spacing_mm", "ml_spacing_mm")
        self.recent_injection_grid_configs = [
            item for item in self.recent_injection_grid_configs
            if any(item.get(key) != config[key] for key in keys)
        ]
        self.recent_injection_grid_configs.insert(0, config)
        self.recent_injection_grid_configs = self.recent_injection_grid_configs[:8]
        self._save_general_settings()

    def add_injection_site_grid(self) -> None:
        if not self._require_idle("Add Injection Grid"):
            return
        if self.injection_sites_coordinate_system != "bregma":
            QMessageBox.warning(self, "Add Injection Grid", "Clear the older site list before adding a grid.")
            return
        if self.coordinate_mode != "bregma" or self.bregma_axis is None:
            QMessageBox.information(
                self,
                "Add Injection Grid",
                "Set Bregma and select Bregma coordinates before creating a grid.",
            )
            return
        dialog = QDialog(self)
        dialog.setWindowTitle("Add Injection Grid")
        layout = QGridLayout(dialog)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setHorizontalSpacing(8)
        layout.setVerticalSpacing(6)
        layout.addWidget(QLabel("The grid is centred on the current Bregma AP/ML position. New sites remain unvalidated."), 0, 0, 1, 2)
        self.injection_grid_recent_combo = QComboBox()
        self._refresh_injection_grid_recent_combo()
        layout.addWidget(QLabel("Recently used"), 1, 0)
        layout.addWidget(self.injection_grid_recent_combo, 1, 1)
        ap_count = NumericLineEdit(2, minimum=1, maximum=20, integer=True)
        ml_count = NumericLineEdit(2, minimum=1, maximum=20, integer=True)
        ap_spacing = QLineEdit()
        ml_spacing = QLineEdit()
        ap_spacing.setPlaceholderText("mm")
        ml_spacing.setPlaceholderText("mm")
        layout.addWidget(QLabel("AP sites"), 2, 0)
        layout.addWidget(ap_count, 2, 1)
        layout.addWidget(QLabel("ML sites"), 3, 0)
        layout.addWidget(ml_count, 3, 1)
        layout.addWidget(QLabel("AP spacing (mm)"), 4, 0)
        layout.addWidget(ap_spacing, 4, 1)
        layout.addWidget(QLabel("ML spacing (mm)"), 5, 0)
        layout.addWidget(ml_spacing, 5, 1)

        def copy_spacing(source: QLineEdit, destination: QLineEdit) -> None:
            if source.text().strip() and not destination.text().strip():
                destination.setText(source.text().strip())

        ap_spacing.editingFinished.connect(lambda: copy_spacing(ap_spacing, ml_spacing))
        ml_spacing.editingFinished.connect(lambda: copy_spacing(ml_spacing, ap_spacing))

        def use_recent(index: int) -> None:
            config = self.injection_grid_recent_combo.itemData(index)
            if not isinstance(config, dict):
                return
            ap_count.setValue(int(config["ap_count"]))
            ml_count.setValue(int(config["ml_count"]))
            ap_spacing.setText(f"{float(config['ap_spacing_mm']):g}")
            ml_spacing.setText(f"{float(config['ml_spacing_mm']):g}")

        self.injection_grid_recent_combo.currentIndexChanged.connect(use_recent)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons, 6, 0, 1, 2)
        if dialog.exec() != QDialog.Accepted:
            return
        try:
            config = {
                "ap_count": int(ap_count.value()),
                "ml_count": int(ml_count.value()),
                "ap_spacing_mm": float(ap_spacing.text().strip().replace(",", ".")),
                "ml_spacing_mm": float(ml_spacing.text().strip().replace(",", ".")),
            }
            if config["ap_spacing_mm"] <= 0 or config["ml_spacing_mm"] <= 0:
                raise ValueError("Spacing must be greater than zero.")
            center_ap, center_ml, _center_dv = self.get_bregma_position()
            for ap_index in range(int(config["ap_count"])):
                ap = center_ap + (ap_index - (int(config["ap_count"]) - 1) / 2.0) * float(config["ap_spacing_mm"])
                for ml_index in range(int(config["ml_count"])):
                    ml = center_ml + (ml_index - (int(config["ml_count"]) - 1) / 2.0) * float(config["ml_spacing_mm"])
                    self.injection_sites.append(InjectionSite(ap=ap, ml=ml, dv=None, generated=True))
            self._remember_injection_grid_config(config)
            self.refresh_injection_sites_list()
            self.set_status(f"Added {int(config['ap_count']) * int(config['ml_count'])} unvalidated injection sites.")
        except (TypeError, ValueError) as exc:
            QMessageBox.warning(self, "Add Injection Grid", f"Enter valid grid settings. {exc}")
        finally:
            if hasattr(self, "injection_grid_recent_combo"):
                del self.injection_grid_recent_combo

    def _require_bregma_site_set_context(self, title: str) -> bool:
        if self.coordinate_mode == "bregma" and self.bregma_axis is not None:
            return True
        QMessageBox.information(
            self,
            title,
            "Set Bregma and select Bregma coordinates before saving or loading an injection site set.",
        )
        return False

    def save_injection_site_set(self) -> None:
        """Save Bregma AP/ML targets, deliberately excluding their surface validation."""
        try:
            self._require_project_coordinates("injection_sites")
        except Exception as exc:
            QMessageBox.warning(self, "Save Injection Sites", str(exc))
            return
        if not self._require_bregma_site_set_context("Save Injection Site Set"):
            return
        if not self.injection_sites:
            QMessageBox.information(self, "Save Injection Site Set", "Add one or more injection sites first.")
            return
        directory = self._config_dir("injection_sites")
        path_str, _selected = QFileDialog.getSaveFileName(
            self,
            "Save Injection Site Set",
            str(directory / "injection_site_set.json"),
            "JSON Files (*.json)",
        )
        if not path_str:
            return
        path = Path(path_str)
        if path.suffix.lower() != ".json":
            path = path.with_suffix(".json")
        payload: dict[str, object] = {
            "format": "neurostar-injection-site-set-v1",
            "coordinate_system": "bregma",
            "sites": [
                {"ap": site.ap, "ml": site.ml}
                for site in self.injection_sites
            ],
        }
        self._write_config_file(path, payload)
        self.set_status(f"Saved {len(self.injection_sites)} injection sites to {path}")

    def load_injection_site_set(self) -> None:
        """Load targets as unvalidated so their surfaces are always rechecked."""
        if not self._require_idle("Load Injection Sites"):
            return
        if not self._require_bregma_site_set_context("Load Injection Site Set"):
            return
        directory = self._config_dir("injection_sites")
        path_str, _selected = QFileDialog.getOpenFileName(
            self,
            "Load Injection Site Set",
            str(directory),
            "JSON Files (*.json)",
        )
        if not path_str:
            return
        try:
            payload = self._read_config_file(Path(path_str))
            if not isinstance(payload, dict):
                raise ValueError("The site-set file must contain a JSON object.")
            if payload.get("coordinate_system") not in {None, "bregma"}:
                raise ValueError("This site set is not stored in Bregma coordinates.")
            raw_sites = payload.get("sites")
            if not isinstance(raw_sites, list) or not raw_sites:
                raise ValueError("The file does not contain any injection sites.")
            sites: list[InjectionSite] = []
            for raw_site in raw_sites:
                if not isinstance(raw_site, dict):
                    raise ValueError("Each injection site must contain AP and ML coordinates.")
                ap = float(raw_site["ap"])
                ml = float(raw_site["ml"])
                if not math.isfinite(ap) or not math.isfinite(ml):
                    raise ValueError("Injection-site coordinates must be finite numbers.")
                sites.append(InjectionSite(ap=ap, ml=ml, dv=None, generated=True))
        except (OSError, KeyError, TypeError, ValueError, json.JSONDecodeError) as exc:
            QMessageBox.warning(self, "Load Injection Site Set", f"Could not load site set. {exc}")
            return
        if self.injection_sites:
            response = QMessageBox.question(
                self,
                "Replace Injection Sites?",
                f"Loading will replace the current {len(self.injection_sites)} injection site(s). Continue?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if response != QMessageBox.Yes:
                return
        if self.nudge_all_sites_active:
            self.nudge_all_sites_btn.setChecked(False)
        self.injection_sites = sites
        self.injection_sites_coordinate_system = "bregma"
        self.refresh_injection_sites_list()
        self.set_status(
            f"Loaded {len(sites)} injection sites. All are unvalidated; run Validate Sites before injection."
        )

    def remove_selected_injection_site(self) -> None:
        if not self._require_idle("Remove Injection Site"):
            return
        row = self.injection_sites_list.currentRow()
        if 0 <= row < len(self.injection_sites):
            del self.injection_sites[row]
            self.refresh_injection_sites_list()

    def clear_injection_sites(self) -> None:
        if not self._require_idle("Clear Injection Sites"):
            return
        self.injection_sites_coordinate_system = "bregma"
        self.injection_sites.clear()
        if self.nudge_all_sites_active:
            self.nudge_all_sites_btn.setChecked(False)
        if self.injection_sites_zoom_combo.currentIndex() == 1:
            self.injection_sites_zoom_combo.setCurrentIndex(2)
        self.refresh_injection_sites_list()

    def start_injection_site_validation(self) -> None:
        if not self._require_idle("Validate Sites"):
            return
        try:
            self._require_project_coordinates("injection_sites")
        except Exception as exc:
            QMessageBox.warning(self, "Validate Sites", str(exc))
            return
        if self._motion_is_active():
            QMessageBox.warning(self, "Validate Sites", "Wait for the current movement, drill, injection, or benchmark to finish first.")
            return
        if not self.injection_sites:
            QMessageBox.information(self, "Validate Sites", "Add one or more injection sites first.")
            return
        if self.nudge_all_sites_active:
            self.nudge_all_sites_btn.setChecked(False)
        choice = QMessageBox(self)
        choice.setWindowTitle("Validate Injection Sites")
        choice.setText("Choose which sites to step through.")
        validate_all = choice.addButton("Validate all", QMessageBox.AcceptRole)
        validate_unvalidated = choice.addButton("Validate unvalidated", QMessageBox.ActionRole)
        choice.addButton(QMessageBox.Cancel)
        choice.exec()
        if choice.clickedButton() == validate_all:
            self._run_injection_site_validation(0, validate_all_sites=True)
        elif choice.clickedButton() == validate_unvalidated:
            start_index = next((index for index, site in enumerate(self.injection_sites) if site.dv is None), None)
            if start_index is None:
                QMessageBox.information(self, "Validate Sites", "All injection sites are already validated.")
                return
            self._run_injection_site_validation(start_index, validate_all_sites=False)

    def show_injection_site_context_menu(self, position) -> None:
        item = self.injection_sites_list.itemAt(position)
        if item is None:
            return
        index = self.injection_sites_list.row(item)
        self.injection_sites_list.setCurrentItem(item)
        menu = QMenu(self)
        validate_action = menu.addAction("Validate this site")
        validate_action.setEnabled(not self._motion_is_active())
        if menu.exec(self.injection_sites_list.viewport().mapToGlobal(position)) == validate_action:
            self.validate_injection_site(index)

    def validate_injection_site(self, index: int) -> None:
        if not self._require_idle("Validate Site"):
            return
        try:
            self._require_project_coordinates("injection_sites")
            if not 0 <= index < len(self.injection_sites):
                return
            if self.nudge_all_sites_active:
                self.nudge_all_sites_btn.setChecked(False)
            self._run_injection_site_validation(index, validate_all_sites=True, single_site=True)
        except Exception as exc:
            QMessageBox.warning(self, "Validate Site", str(exc))

    def _move_to_injection_site_for_validation(self, site: InjectionSite) -> bool:
        """Approach at the user's configured height above GUI Bregma."""
        target_axis = self._bregma_to_axis((site.ap, site.ml, -self.validation_clearance_mm))
        return self._move_through_axis_positions_with_progress(
            self._axis_clearance_path(target_axis, target_axis[2]),
            title="Moving to Injection Site",
            message=f"Moving to the site {self.validation_clearance_mm:g} mm above Bregma DV zero. Waiting for StereoDrive to report arrival…",
        )

    def save_validation_clearance(self) -> None:
        if not self._require_idle("Validation Height"):
            self.validation_clearance_edit.setValue(self.validation_clearance_mm)
            return
        self.validation_clearance_mm = float(self.validation_clearance_edit.value())
        self._save_general_settings()
        self.set_status(f"All site validations will start {self.validation_clearance_mm:g} mm above GUI Bregma.")

    def _move_to_axis_position_with_progress(
        self,
        target_axis: tuple[float, float, float],
        *,
        title: str,
        message: str,
        delay_seconds: float = 0.75,
        clearance_mm: float = 0.5,
        stage_messages: list[str] | None = None,
        allow_validation_dialog: bool = False,
    ) -> bool:
        return self._move_through_axis_positions_with_progress(
            self._axis_clearance_path(target_axis, self.bregma_axis[2] - clearance_mm)
            if self.bregma_axis is not None else [target_axis],
            title=title, message=message, delay_seconds=delay_seconds,
            stage_messages=stage_messages,
            allow_validation_dialog=allow_validation_dialog,
        )

    def _move_through_axis_positions_with_progress(
        self,
        target_axes: list[tuple[float, float, float]],
        *,
        title: str,
        message: str,
        delay_seconds: float = 0.75,
        stage_messages: list[str] | None = None,
        allow_validation_dialog: bool = False,
    ) -> bool:
        """Move through one or more Axis targets with one cancellable progress dialog."""
        if not target_axes:
            return True
        if not self._require_idle(title, allow_validation_dialog=allow_validation_dialog):
            return False
        if getattr(self.controller,"direct_api",False):
            self.controller.validate_axis_path(target_axes)
        self.controller.prepare_motion()
        cancelled = threading.Event()
        result: dict[str, object] = {}
        progress_state = {"message": message}

        def move_worker() -> None:
            try:
                for target_index, target_axis in enumerate(target_axes):
                    if cancelled.is_set():
                        return
                    description = stage_messages[target_index] if stage_messages and target_index < len(stage_messages) else message
                    progress_state["message"] = (
                        f"{description}\n\nStage {target_index + 1}/{len(target_axes)}: "
                        f"waiting for Axis AP {target_axis[0]:.2f}, ML {target_axis[1]:.2f}, DV {target_axis[2]:.2f} mm."
                    )
                    self.controller.goto_axis_position(*target_axis, delay_seconds=delay_seconds,
                                                       stop_requested=cancelled.is_set)
                    self.controller.wait_for_axis_position(*target_axis, stop_requested=cancelled.is_set,
                        position_callback=self.validation_move_position_signal.emit)
                result["completed"] = True
            except Exception as exc:
                result["error"] = exc
                try:
                    self.controller.stop()
                    self.controller.wait_until_stopped()
                except Exception as stop_exc:
                    result["error"] = stop_exc

        dialog = QDialog(self)
        dialog.setWindowTitle(title)
        dialog.setModal(True)
        dialog.setWindowFlag(Qt.WindowCloseButtonHint, False)
        layout = QVBoxLayout(dialog)
        message_label = QLabel(message)
        message_label.setWordWrap(True)
        message_label.setMinimumWidth(500)
        layout.addWidget(message_label)
        progress = QProgressBar()
        progress.setRange(0, 0)
        layout.addWidget(progress)
        cancel_button = QPushButton("Cancel Movement (Esc)")
        layout.addWidget(cancel_button)
        dialog.setMinimumWidth(540)

        def request_cancel() -> None:
            if cancelled.is_set():
                return
            cancelled.set()
            cancel_button.setEnabled(False)
            progress_state["message"] = "Stopping StereoDrive movement and waiting for confirmation…"
            message_label.setText(progress_state["message"])
            try:
                self.controller.stop()
            except Exception:
                pass

        cancel_button.clicked.connect(request_cancel)
        worker = threading.Thread(target=move_worker, daemon=True)
        timer = QTimer(dialog)

        def check_worker() -> None:
            if message_label.text() != progress_state["message"]:
                message_label.setText(progress_state["message"])
            if worker.is_alive() and getattr(self.controller, "direct_api", False):
                try:
                    self._set_validation_move_position(self.controller.get_current_axis_position())
                except Exception:
                    # Do not present a stale marker as an actual position.
                    for view in (self.top_view, self.injection_sites_view):
                        view.current_point = None
                        view.update()
            if not worker.is_alive():
                timer.stop()
                dialog.accept()

        timer.timeout.connect(check_worker)
        self.validation_move_active = True
        self.validation_move_cancel_callback = request_cancel
        worker.start()
        timer.start(50)
        try:
            dialog.exec()
        finally:
            timer.stop()
            self.validation_move_active = False
            self.validation_move_cancel_callback = None
        error = result.get("error")
        if isinstance(error, Exception) and (not cancelled.is_set() or "cancelled" not in str(error).lower()):
            raise error
        if cancelled.is_set():
            self.controller.wait_until_stopped()
            self.set_status("Movement cancelled; stopped position confirmed.")
            return False
        if not result.get("completed"):
            raise StereoDriveError("StereoDrive move ended without confirming arrival.")
        return True

    def _run_named_motion_with_progress(self, command, *, title: str, message: str) -> bool:
        """Run a Home/Work command when StereoDrive does not expose its target coordinates."""
        if not self._require_idle(title):
            return False
        self.controller.prepare_motion()
        initial_axis = self.controller.get_current_axis_position()
        cancelled = threading.Event()
        result: dict[str, object] = {}

        def move_worker() -> None:
            try:
                command()
                self.controller.wait_for_named_motion(initial_axis, stop_requested=cancelled.is_set,
                    position_callback=self.validation_move_position_signal.emit)
                result["completed"] = True
            except Exception as exc:
                result["error"] = exc
                try:
                    self.controller.stop()
                    self.controller.wait_until_stopped()
                except Exception as stop_exc:
                    result["error"] = stop_exc

        dialog = QDialog(self)
        dialog.setWindowTitle(title)
        dialog.setModal(True)
        dialog.setWindowFlag(Qt.WindowCloseButtonHint, False)
        layout = QVBoxLayout(dialog)
        message_label = QLabel(message)
        message_label.setWordWrap(True)
        layout.addWidget(message_label)
        progress = QProgressBar()
        progress.setRange(0, 0)
        layout.addWidget(progress)
        cancel_button = QPushButton("Cancel Movement (Esc)")
        layout.addWidget(cancel_button)

        def request_cancel() -> None:
            if cancelled.is_set():
                return
            cancelled.set()
            cancel_button.setEnabled(False)
            message_label.setText("Stopping StereoDrive movement and waiting for confirmation…")
            try:
                self.controller.stop()
            except Exception:
                pass

        cancel_button.clicked.connect(request_cancel)
        worker = threading.Thread(target=move_worker, daemon=True)
        timer = QTimer(dialog)

        def check_worker() -> None:
            if not worker.is_alive():
                timer.stop()
                dialog.accept()

        timer.timeout.connect(check_worker)
        self.validation_move_active = True
        self.validation_move_cancel_callback = request_cancel
        worker.start()
        timer.start(50)
        try:
            dialog.exec()
        finally:
            timer.stop()
            self.validation_move_active = False
            self.validation_move_cancel_callback = None
        error = result.get("error")
        if isinstance(error, Exception) and (not cancelled.is_set() or "cancelled" not in str(error).lower()):
            raise error
        if cancelled.is_set():
            self.controller.wait_until_stopped()
            self.set_status("Movement cancelled; stopped position confirmed.")
            return False
        if not result.get("completed"):
            raise StereoDriveError("StereoDrive move ended without confirming arrival.")
        return True

    def _validation_dialog(self, index: int, total: int, site: InjectionSite, *, single_site: bool = False) -> tuple[str, QDialog]:
        dialog = QDialog(self)
        dialog.setWindowTitle("Validate Injection Site")
        dialog.setProperty("allow_motor_shortcuts",True)
        dialog.setModal(True)
        dialog.setFixedWidth(max(640, self.width() // 2))
        layout = QVBoxLayout(dialog)
        state = "unvalidated" if site.dv is None else f"surface DV {site.dv:.2f} mm"
        message_label = QLabel(
            f"Site {index + 1} of {total}: AP {site.ap:.2f}, ML {site.ml:.2f} ({state})\n\n"
            f"The manipulator is at this site, {self.validation_clearance_mm:g} mm above Bregma DV zero. Use the normal keyboard nudges "
            "to refine AP/ML and lower DV until the tool touches surface."
        )
        message_label.setWordWrap(True)
        dialog.validation_message_label = message_label
        layout.addWidget(message_label)
        buttons_layout = QHBoxLayout()
        buttons_layout.setSpacing(8)
        validate_button = QPushButton("Validate" if single_site else "Validate and Next")
        next_button = QPushButton("Skip" if single_site else "Next Without Validating")
        delete_button = QPushButton("Delete Point")
        cancel_button = QPushButton("Cancel")
        action_buttons = (validate_button, next_button, delete_button, cancel_button)
        button_minimum_width = max(button.sizeHint().width() for button in action_buttons)
        for button in action_buttons:
            button.setMinimumWidth(button_minimum_width)
            button.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
            buttons_layout.addWidget(button, 1)
        validate_button.setDefault(True)
        validate_button.setAutoDefault(True)
        dialog.validation_action_buttons = action_buttons
        layout.addLayout(buttons_layout)
        result = {"action": "cancel"}

        def choose(action: str) -> None:
            if action == "validate" and self.controller.has_active_motion():
                self.set_status("Wait for the current nudge to finish, or cancel it, before validating the surface.")
                return
            result["action"] = action
            dialog.accept()

        validate_button.clicked.connect(lambda: choose("validate"))
        next_button.clicked.connect(lambda: choose("next"))
        delete_button.clicked.connect(lambda: choose("delete"))
        cancel_button.clicked.connect(dialog.reject)
        self.validation_modal_active = True
        try:
            dialog.exec()
        finally:
            self.validation_modal_active = False
            if self.controller.has_active_motion():
                self.stop_motion()
                self.controller.wait_until_stopped()
        return str(result["action"]), dialog

    def _next_validation_index(self, index: int, validate_all_sites: bool) -> int | None:
        if validate_all_sites:
            return index + 1 if index + 1 < len(self.injection_sites) else None
        for candidate in range(index + 1, len(self.injection_sites)):
            if self.injection_sites[candidate].dv is None:
                return candidate
        return None

    def _run_injection_site_validation(self, start_index: int, validate_all_sites: bool, *, single_site: bool = False) -> None:
        index: int | None = start_index
        try:
            while index is not None and index < len(self.injection_sites):
                site = self.injection_sites[index]
                self.refresh_injection_sites_list(active_index=index)
                self.set_status(f"Moving to injection site {index + 1}/{len(self.injection_sites)} for validation.")
                if not self._move_to_injection_site_for_validation(site):
                    break
                action, _dialog = self._validation_dialog(index, len(self.injection_sites), site, single_site=single_site)
                if action == "cancel":
                    self.set_status("Injection-site validation stopped.")
                    break
                if action == "validate":
                    ap, ml, dv = self.get_bregma_position()
                    self.injection_sites[index] = InjectionSite(ap=ap, ml=ml, dv=dv, generated=False)
                    self.set_status(f"Validated injection site {index + 1}.")
                elif action == "delete":
                    del self.injection_sites[index]
                    self.set_status(f"Deleted injection site {index + 1}.")
                    if single_site:
                        break
                    if validate_all_sites:
                        index = index if index < len(self.injection_sites) else None
                    else:
                        index = next(
                            (candidate for candidate in range(index, len(self.injection_sites))
                            if self.injection_sites[candidate].dv is None),
                            None,
                        )
                    continue
                if single_site:
                    break
                index = self._next_validation_index(index, validate_all_sites)
            else:
                self.set_status("Injection-site validation complete.")
                QMessageBox.information(self, "Validate Sites", "No more sites remain in this validation pass.")
        except Exception as exc:
            QMessageBox.critical(self, "Validate Sites", str(exc))
        finally:
            self.refresh_injection_sites_list()

    def refresh_injection_sites_list(self, active_index: int | None = None) -> None:
        self.injection_sites_list.clear()
        for index, site in enumerate(self.injection_sites, start=1):
            if self.injection_sites_coordinate_system != "bregma":
                item = QListWidgetItem(f"{index}. AP {site.ap:.2f}, ML {site.ml:.2f} — reference unknown; recreate/load sites")
                item.setForeground(QColor("#a3a3a3"))
            elif site.dv is None:
                item = QListWidgetItem(f"{index}. AP {site.ap:.2f}, ML {site.ml:.2f} — unvalidated")
                item.setForeground(QColor("#a3a3a3"))
            else:
                item = QListWidgetItem(f"{index}. AP {site.ap:.2f}, ML {site.ml:.2f}, surface DV {site.dv:.2f}")
                item.setForeground(QColor("#111827"))
            self.injection_sites_list.addItem(item)
        if active_index is not None and 0 <= active_index < self.injection_sites_list.count():
            item = self.injection_sites_list.item(active_index)
            item.setBackground(QColor("#2563eb"))
            item.setForeground(QColor("#ffffff"))
            self.injection_sites_list.setCurrentRow(active_index)
            self.injection_sites_list.scrollToItem(item)
        self.refresh_injection_sequence_summary()
        if hasattr(self, "injection_sites_view"):
            self.redraw_views()

    def _active_injection_sites(self) -> list[InjectionSite]:
        self._require_project_coordinates("injection_sites")
        if self.injection_sites:
            unvalidated = [index + 1 for index, site in enumerate(self.injection_sites) if site.dv is None]
            if unvalidated:
                numbers = ", ".join(str(index) for index in unvalidated)
                raise StereoDriveError(f"Validate injection site(s) {numbers} before starting an injection.")
            return list(self.injection_sites)
        ap, ml, dv = self.get_bregma_position()
        return [InjectionSite(ap=ap, ml=ml, dv=dv)]

    def _offer_validation_before_injection(self, start_index: int = 0) -> bool:
        """Offer surface validation instead of silently refusing unvalidated sites."""
        unvalidated = [
            index for index in range(max(0, start_index), len(self.injection_sites))
            if self.injection_sites[index].dv is None
        ]
        if not unvalidated:
            return False
        numbers = ", ".join(str(index + 1) for index in unvalidated)
        prompt = QMessageBox(self)
        prompt.setWindowTitle("Injection Sites Need Validation")
        prompt.setText(f"Injection site(s) {numbers} need surface validation. Validate before starting?")
        validate_button = prompt.addButton("Validate Sites", QMessageBox.AcceptRole)
        prompt.addButton(QMessageBox.Cancel)
        prompt.exec()
        if prompt.clickedButton() == validate_button:
            if start_index:
                self._run_injection_site_validation(start_index, validate_all_sites=False)
            else:
                self.start_injection_site_validation()
            # Validation runs its guided dialogs synchronously. Continue into
            # injection only when every site in this run is now surface-set.
            if not self.injection_sites or start_index >= len(self.injection_sites):
                return True
            return any(self.injection_sites[index].dv is None
                       for index in range(max(0, start_index), len(self.injection_sites)))
        return True

    def start_single_injection(self) -> None:
        if self.injection_thread is not None and self.injection_thread.is_alive():
            self.pause_resume_injection()
            return
        if not getattr(self.controller,"supports_injection_protocol",True):
            QMessageBox.warning(self,"Direct USB setup","Connect with calibrated USB first. Continuous flow is not implemented.")
            return
        if not self._require_idle("Injection"):
            return
        try:
            if self._offer_validation_before_injection():
                return
            sites = self._active_injection_sites()
            settings = self._injection_protocol_settings()
            self._set_number_edit(self.single_injection_volume_nl, settings.main_volume_nl)
            self._set_number_edit(self.insertion_injection_rate_nl_min, settings.insertion_rate_nl_min)
            self._set_number_edit(self.main_injection_rate_nl_min, settings.main_rate_nl_min)
            self._set_number_edit(self.injection_depth_mm, settings.injection_depth_mm)
            self._set_number_edit(self.insert_retract_speed_um_s, settings.insert_retract_speed_um_s)
            self._set_number_edit(self.movement_overshoot_mm, settings.overshoot_mm)
            self._set_number_edit(self.post_inject_pause_s, settings.post_inject_pause_s)
            injection_plan = self._main_injection_step_plan(settings.main_volume_nl)
            if not injection_plan:
                return
            self.sync_syringe_position_before_injection()
            required_volume_nl, _insertion_volume_nl, _test_volume_total_nl = self._estimated_total_syringe_volume_nl(
                settings,
                len(sites),
            )
            test_volume_nl = self._rounded_test_volume()
            self.ensure_total_syringe_capacity(required_volume_nl)
            self._start_injection_sequence(
                sites=sites,
                settings=settings,
                injection_plan=injection_plan,
                check_blocked=self.block_check.isChecked(),
                test_volume_nl=test_volume_nl,
                start_site_offset=0,
                total_site_count=len(sites),
                initial_status=(
                    f"Ready: {len(sites)} site(s), {settings.main_volume_nl} nl; insertion "
                    f"{settings.insertion_rate_nl_min:.1f}, main {settings.main_rate_nl_min:.1f} nl/min"
                ),
            )
        except Exception as exc:
            QMessageBox.warning(self, "Injection", str(exc))

    def start_injection_at_current_position(self) -> None:
        """Run one recipe at the current position, treating it as the surface."""
        if self.injection_thread is not None and self.injection_thread.is_alive():
            return
        if not getattr(self.controller, "supports_injection_protocol", True):
            QMessageBox.warning(self, "Direct USB setup", "Connect with calibrated USB first. Continuous flow is not implemented.")
            return
        if not self._require_idle("Single Injection"):
            return
        try:
            self._require_project_coordinates("injection_sites")
            current_axis = tuple(self.controller.get_current_axis_position())
            ap, ml, dv = self._axis_to_bregma(current_axis)
            site = InjectionSite(ap=ap, ml=ml, dv=dv)
            settings = self._injection_protocol_settings()
            self._set_number_edit(self.single_injection_volume_nl, settings.main_volume_nl)
            self._set_number_edit(self.insertion_injection_rate_nl_min, settings.insertion_rate_nl_min)
            self._set_number_edit(self.main_injection_rate_nl_min, settings.main_rate_nl_min)
            self._set_number_edit(self.injection_depth_mm, settings.injection_depth_mm)
            self._set_number_edit(self.insert_retract_speed_um_s, settings.insert_retract_speed_um_s)
            self._set_number_edit(self.movement_overshoot_mm, settings.overshoot_mm)
            self._set_number_edit(self.post_inject_pause_s, settings.post_inject_pause_s)
            injection_plan = self._main_injection_step_plan(settings.main_volume_nl)
            if not injection_plan:
                return
            test_volume_nl = self._rounded_test_volume()
            self.sync_syringe_position_before_injection()
            required_volume_nl, _insertion_volume_nl, _test_volume_total_nl = (
                self._estimated_total_syringe_volume_nl(settings, 1)
            )
            self.ensure_total_syringe_capacity(required_volume_nl)
            self._start_injection_sequence(
                sites=[site],
                settings=settings,
                injection_plan=injection_plan,
                check_blocked=self.block_check.isChecked(),
                test_volume_nl=test_volume_nl,
                start_site_offset=0,
                total_site_count=1,
                initial_status=(
                    f"Ready: single injection at current position, {settings.main_volume_nl} nl; "
                    f"insertion {settings.insertion_rate_nl_min:.1f}, "
                    f"main {settings.main_rate_nl_min:.1f} nl/min"
                ),
            )
        except Exception as exc:
            QMessageBox.warning(self, "Single Injection", str(exc))

    def resume_injection_from_selected(self) -> None:
        if not getattr(self.controller, "supports_injection_protocol", True):
            QMessageBox.warning(self, "Injection", "Enable calibrated pulsed workflows in USB setup before resuming.")
            return
        if not self._require_idle("Injection"):
            return
        if self.injection_thread is not None and self.injection_thread.is_alive():
            return
        if not self.injection_sites:
            QMessageBox.information(self, "Injection", "Resume from selected requires stored injection sites.")
            return
        row = self.injection_sites_list.currentRow()
        if not (0 <= row < len(self.injection_sites)):
            QMessageBox.information(self, "Injection", "Select the site to resume from in the injection site list.")
            return
        selected_site = self.injection_sites[row]
        unvalidated = [index + 1 for index, site in enumerate(self.injection_sites[row:], start=row) if site.dv is None]
        if unvalidated:
            if self._offer_validation_before_injection(row):
                return
            if selected_site not in self.injection_sites:
                return
            row = self.injection_sites.index(selected_site)
        try:
            self._require_project_coordinates("injection_sites")
            settings = self._injection_protocol_settings()
            self._set_number_edit(self.single_injection_volume_nl, settings.main_volume_nl)
            self._set_number_edit(self.insertion_injection_rate_nl_min, settings.insertion_rate_nl_min)
            self._set_number_edit(self.main_injection_rate_nl_min, settings.main_rate_nl_min)
            self._set_number_edit(self.injection_depth_mm, settings.injection_depth_mm)
            self._set_number_edit(self.insert_retract_speed_um_s, settings.insert_retract_speed_um_s)
            self._set_number_edit(self.movement_overshoot_mm, settings.overshoot_mm)
            self._set_number_edit(self.post_inject_pause_s, settings.post_inject_pause_s)
            remaining_sites = list(self.injection_sites[row:])
            injection_plan = self._main_injection_step_plan(settings.main_volume_nl)
            if not injection_plan:
                return
            self.sync_syringe_position_before_injection()
            required_volume_nl, _insertion_volume_nl, _test_volume_total_nl = self._estimated_total_syringe_volume_nl(
                settings,
                len(remaining_sites),
            )
            test_volume_nl = self._rounded_test_volume()
            self.ensure_total_syringe_capacity(required_volume_nl)
            self._start_injection_sequence(
                sites=remaining_sites,
                settings=settings,
                injection_plan=injection_plan,
                check_blocked=self.block_check.isChecked(),
                test_volume_nl=test_volume_nl,
                start_site_offset=row,
                total_site_count=len(self.injection_sites),
                initial_status=f"Resuming from selected site {row + 1}/{len(self.injection_sites)}",
            )
        except Exception as exc:
            QMessageBox.warning(self, "Injection", str(exc))

    def _preflight_pulsed_injections(self,sites,settings,check_blocked,test_volume_nl):
        clearance=getattr(self,"pulsed_clearance_mm",self.validation_clearance_mm)
        count=len(sites)*(settings.main_volume_nl+pulsed_protocol.insertion_volume(settings)
                          +(2*test_volume_nl if check_blocked else 0))//10
        if count>500:raise StereoDriveError("Entire workflow exceeds the Nano 5 µL syringe capacity, including insertion and two tests/site.")
        self.controller.validate_piston_steps([-10]*int(count))
        current=self.controller.get_current_axis_position();plans=[]
        for site in sites:
            plan=pulsed_protocol.injection_plan(current,site,settings,self.injection_clearance_axis_dv,clearance)
            plans.append(plan);current=next(e.target for e in reversed(plan) if e.target is not None)
        self.controller.validate_axis_path([e.target for plan in plans for e in plan if e.target is not None])
        return plans

    def _run_pulsed_injections(self,sites,settings,check_blocked,test_volume_nl,start_offset,total_count):
        plans=self._preflight_pulsed_injections(sites,settings,check_blocked,test_volume_nl)
        total_count=total_count or len(sites)
        steps=self._sequence_step_indexes(settings,check_blocked)
        phase_index={'approach':'approach','surface':'approach','insert':'advance','insertion_dose':'advance',
                     'overshoot_retract':'retract','main_dose':'main_injection','hold':'pause',
                     'surface_retract':'return','return_above':'return'}
        for relative,(site,plan) in enumerate(zip(sites,plans)):
            site_index=start_offset+relative
            self.active_injection_site_signal.emit(site_index)
            while True:
                completed=[0]
                inserted_mm=[0.0]
                delivered_dose_nl=[0]
                pbs_prompted=[False]
                insertion_depth=max(0.0,settings.injection_depth_mm)
                site_volume_nl=settings.main_volume_nl+pulsed_protocol.insertion_volume(settings)
                def on_event(event):
                    self.sequence_step_signal.emit(steps.get(phase_index[event.phase],steps['approach']))
                    completed[0]+=1
                    fraction=completed[0]/max(1,len(plan))
                    self.injection_site_progress_signal.emit(int(fraction*100))
                    if event.phase in ('insert','overshoot_retract') and event.target is not None:
                        inserted_mm[0]=max(inserted_mm[0],min(insertion_depth,event.target[2]-site.dv))
                    if event.phase in ('insertion_dose','main_dose'):
                        delivered_dose_nl[0]+=event.volume_nl
                    if event.phase in ('insert','overshoot_retract','insertion_dose','main_dose'):
                        detail=self._format_injection_metrics(
                            inserted_mm[0],insertion_depth,delivered_dose_nl[0],site_volume_nl
                        )
                    else:
                        detail=f"{event.phase.replace('_',' ').capitalize()}"
                    if event.phase in ('overshoot_retract','surface_retract','return_above') and event.target is not None:
                        position=self._injection_dv_position_label(event.target)
                        detail = f"{detail}; retracting {position}" if event.phase == 'overshoot_retract' else f"Retracting {position}"
                    if event.phase == 'surface_retract' and not pbs_prompted[0]:
                        pbs_prompted[0] = True
                        if not self._wait_for_pbs_removal_confirmation():
                            raise pulsed_protocol.PulseCancelled('Sequence stopped before PBS removal confirmation')
                    self.injection_progress_signal.emit(int((site_index+fraction)/max(1,total_count)*100),
                        detail)
                    planned_overshoot_dv=site.dv+settings.injection_depth_mm+settings.overshoot_mm
                    if (self._confirm_insertion_enabled() and event.phase=='insert' and event.target is not None
                            and abs(event.target[2]-planned_overshoot_dv)<1e-6):
                        keep_running,_paused_s=self._confirm_pipette_insertion(planned_overshoot_dv,settings)
                        if not keep_running:
                            raise pulsed_protocol.PulseCancelled('Sequence stopped during insertion confirmation')
                pulsed_protocol.execute(self.controller,plan,stop_requested=self.injection_stop_requested.is_set,
                    pause_requested=self.injection_pause_requested.is_set,on_event=on_event,
                    on_delivered=self.syringe_position_signal.emit)
                if self.injection_stop_requested.is_set():
                    raise pulsed_protocol.PulseCancelled('Sequence stopped')
                repeat_site=False
                if check_blocked:
                    self.sequence_step_signal.emit(steps['block'])
                    repeat_site=self._run_block_test(
                        site, settings, test_volume_nl,
                        overall_progress_percent=int((site_index + 1) / max(1, total_count) * 100),
                        site_number=site_index+1,
                    )
                if not repeat_site:
                    break
                self._ensure_repeat_site_capacity(settings,test_volume_nl,check_blocked)
                self.active_injection_site_signal.emit(site_index)
                self.injection_site_progress_signal.emit(0)
                self.injection_progress_signal.emit(
                    int((site_index + 1) / max(1,total_count) * 100),
                    f"Repeating injection at site {site_index+1}/{total_count}",
                )
        self.sequence_step_signal.emit(-1);self.active_injection_site_signal.emit(-1)
        self.injection_progress_signal.emit(100, "Injection sequence complete")
        self.injection_finished_signal.emit("Pulsed injection workflow complete (estimated piston displacement, not measured delivery)")

    def _start_injection_sequence(
        self,
        sites: list[InjectionSite],
        settings: InjectionProtocolSettings,
        injection_plan: list[int],
        check_blocked: bool,
        test_volume_nl: int,
        start_site_offset: int,
        total_site_count: int,
        initial_status: str,
    ) -> None:
        if not getattr(self.controller, "supports_injection_protocol", True):
            raise StereoDriveError("Calibrated pulsed workflows are not enabled; no movements were requested.")
        self._require_project_coordinates("injection_sites")
        # Preserve the user-facing Bregma-frame injection coordinates before
        # converting the worker's copy to mechanical Axis coordinates.
        self._active_injection_record_start = len(self.injection_export_records)
        # Keep the defaults local as well as module constants so the export
        # path remains usable in lightweight/headless test harnesses that
        # extract GUI methods without importing the module globals.
        needle_offset_ap = globals().get("NEEDLE_OFFSET_AP_MM", 5.0)
        needle_offset_ml = globals().get("NEEDLE_OFFSET_ML_MM", 21.7)
        for relative, site in enumerate(sites):
            record = {
                "site_number": len(self.injection_export_records) + relative + 1,
                "surface_bregma": (site.ap, site.ml, site.dv),
                "needle_ap_mm": site.ap + needle_offset_ap,
                "needle_ml_mm": site.ml + needle_offset_ml,
                "requested_depth_mm": settings.injection_depth_mm,
                # Injection depth is measured from the local brain surface at
                # this site. It is not a global Bregma-frame DV target: the
                # surface varies across the craniotomy and is intentionally
                # not added here.
                "injection_dv_mm": settings.injection_depth_mm,
                "bregma_axis_at_injection": self.bregma_axis,
                "outcome": "requested",
            }
            self.injection_export_records.append(record)
        self._write_session_log()
        # Saved sites stay GUI-Bregma-relative; workers receive frozen Axis targets.
        sites = [InjectionSite(*self._bregma_to_axis((site.ap, site.ml, site.dv)), generated=site.generated)
                 for site in sites]
        self.event_log.write(
            "injection.sequence_requested",
            sites=[{"ap_axis_mm": site.ap, "ml_axis_mm": site.ml, "dv_axis_mm": site.dv}
                   for site in sites],
            settings=vars(settings),
            injection_steps_nl=list(injection_plan),
            check_blocked=bool(check_blocked),
            test_volume_nl=test_volume_nl,
            start_site_offset=start_site_offset,
            total_site_count=total_site_count,
        )
        self.injection_clearance_axis_dv = self.bregma_axis[2] - self.validation_clearance_mm
        self.pulsed_clearance_mm=self.validation_clearance_mm
        if getattr(self.controller,"pulsed_protocol",False):
            self._preflight_pulsed_injections(sites,settings,check_blocked,test_volume_nl)
        try:self.controller.prepare_motion()
        except Exception as exc:
            QMessageBox.warning(self,"Injection setup",str(exc));return
        if self.nudge_all_sites_active:
            self.nudge_all_sites_btn.setChecked(False)
        self.injection_pause_requested.clear()
        self.injection_stop_requested.clear()
        self.injection_status_site_index = start_site_offset
        self.injection_status_site_count = total_site_count
        self.injection_progress.setValue(int((start_site_offset / max(1, total_site_count)) * 100))
        self.injection_site_progress.setValue(0)
        self.set_status(initial_status)
        self.start_injection_btn.setEnabled(True)
        self.start_injection_btn.setText("Pause")
        self.injection_thread = threading.Thread(
            target=self._run_injection_protocol,
            args=(
                sites,
                settings,
                injection_plan,
                check_blocked,
                test_volume_nl,
                start_site_offset,
                total_site_count,
            ),
            daemon=True,
        )
        self.injection_thread.start()
        self.event_log.write("injection.sequence_started", site_count=len(sites),
                             start_site_offset=start_site_offset)
        self.set_injection_sequence_controls_active(True)

    def pause_resume_injection(self) -> None:
        if self.injection_thread is None or not self.injection_thread.is_alive():
            return
        if self.injection_pause_requested.is_set():
            self.event_log.write("injection.resume_requested")
            self.injection_pause_requested.clear()
            self.start_injection_btn.setText("Pause")
            self.set_status("Injection resumed")
        else:
            self.event_log.write("injection.pause_requested")
            self.injection_pause_requested.set()
            self.start_injection_btn.setText("Resume")
            self.set_status("Injection paused")

    def stop_injection(self) -> None:
        self.event_log.write("injection.stop_requested", operation_active=self.injection_thread is not None
                             and self.injection_thread.is_alive())
        with self._manual_syringe_queue_lock:
            manual_queue_active = self._manual_syringe_queue_active
            manual_queue_already_stopping = self._manual_syringe_queue_cancelled
            if manual_queue_active:
                self._manual_syringe_queue_cancelled = True
                self._manual_syringe_queue.clear()
                self._manual_syringe_queue_projected_nl = None
        if manual_queue_active:
            self.syringe_position_signal.emit(None)
            if manual_queue_already_stopping and not (self.injection_thread is not None and self.injection_thread.is_alive()):
                self.set_status("Syringe pulse Stop is already in progress.")
                return
        self.injection_stop_requested.set()
        self.set_status("Stopping injection")
        try:
            self.controller.stop()
        except Exception as exc:
            self.set_status(f"Could not stop manipulator: {exc}")
        if not getattr(self.controller,"direct_api",False):
            try:self.controller.stop_injectomate_motion()
            except Exception:pass
        self._start_syringe_position_scale_read(wait_for_injection_thread=True)

    def _rounded_test_volume(self) -> int:
        volume_nl = self._nearest_supported_injection_volume(self._line_int(self.block_test_volume_nl, 20, 10, 2000))
        self._set_number_edit(self.block_test_volume_nl, volume_nl)
        return volume_nl

    def _run_injection_protocol(
        self,
        sites: list[InjectionSite],
        settings: InjectionProtocolSettings,
        injection_plan: list[int],
        check_blocked: bool,
        test_volume_nl: int,
        start_site_offset: int = 0,
        total_site_count: int | None = None,
    ) -> None:
        try:
            if not getattr(self.controller, "supports_injection_protocol", True):
                raise StereoDriveError("Calibrated pulsed workflows are not enabled.")
            if getattr(self.controller,"pulsed_protocol",False):
                self._run_pulsed_injections(sites,settings,check_blocked,test_volume_nl,start_site_offset,total_site_count)
                return
            total_units = max(1, total_site_count if total_site_count is not None else len(sites))
            step_indexes = self._sequence_step_indexes(settings, check_blocked)
            for relative_site_index, site in enumerate(sites, start=1):
                site_index = start_site_offset + relative_site_index
                if self.injection_stop_requested.is_set():
                    break
                self.active_injection_site_signal.emit(site_index - 1)
                self.sequence_step_signal.emit(step_indexes["approach"])
                self.injection_progress_signal.emit(
                    int(((site_index - 1) / total_units) * 100),
                    f"Moving to 1 mm above surface for site {site_index}/{total_units}",
                )
                above_dv = self._above_surface_dv(site)
                self._approach_axis_position((site.ap, site.ml, above_dv),
                                             self.injection_clearance_axis_dv,
                                             self.injection_stop_requested.is_set)
                self.controller.wait_for_axis_position(
                    site.ap,
                    site.ml,
                    above_dv,
                    tolerance_mm=0.02,
                    timeout_seconds=60.0,
                    poll_seconds=0.1,
                    stop_requested=self.injection_stop_requested.is_set,
                )
                if self.injection_stop_requested.is_set():
                    break
                while not self.injection_stop_requested.is_set():
                    self._run_protocol_at_site(
                        site,
                        settings,
                        injection_plan,
                        step_indexes,
                        site_index,
                        total_units,
                    )
                    if self.injection_stop_requested.is_set() or not check_blocked:
                        break
                    self.sequence_step_signal.emit(step_indexes["block"])
                    repeat_site = self._run_block_test(
                        site, settings, test_volume_nl,
                        overall_progress_percent=int(site_index / max(1, total_units) * 100),
                        site_number=site_index,
                    )
                    if not repeat_site:
                        break
                    self._ensure_repeat_site_capacity(settings,test_volume_nl,check_blocked)
                    self.active_injection_site_signal.emit(site_index-1)
                    self.injection_site_progress_signal.emit(0)
                    self.injection_progress_signal.emit(
                        int(site_index / max(1,total_units) * 100),
                        f"Repeating injection at site {site_index}/{total_units}",
                    )
            if self.injection_stop_requested.is_set():
                self.controller.stop()
                self.controller.wait_until_stopped()
                self.sequence_step_signal.emit(-1)
                self.active_injection_site_signal.emit(-1)
                self.injection_finished_signal.emit("Injection stopped")
            else:
                self.sequence_step_signal.emit(-1)
                self.active_injection_site_signal.emit(-1)
                self.injection_finished_signal.emit("Injection protocol complete")
        except Exception as exc:
            try:
                self.controller.stop()
                self.controller.wait_until_stopped()
            except Exception as stop_exc:
                self.sequence_step_signal.emit(-1)
                self.active_injection_site_signal.emit(-1)
                self.injection_finished_signal.emit(f"Stop confirmation failed: {stop_exc}. Original error: {exc}")
                return
            if self.injection_stop_requested.is_set():
                self.sequence_step_signal.emit(-1)
                self.active_injection_site_signal.emit(-1)
                self.injection_finished_signal.emit("Injection stopped")
                return
            message = str(exc)
            if "Maximum movement" in message or "limit" in message:
                self.syringe_limit_warning_signal.emit(message)
            self.sequence_step_signal.emit(-1)
            self.active_injection_site_signal.emit(-1)
            self.injection_finished_signal.emit(str(exc))

    def _run_protocol_at_site(
        self,
        site: InjectionSite,
        settings: InjectionProtocolSettings,
        injection_plan: list[int],
        step_indexes: dict[str, int],
        site_index: int,
        site_count: int,
    ) -> None:
        self.sequence_step_signal.emit(step_indexes["approach"])
        self.injection_progress_signal.emit(
            int(((site_index - 1) / max(1, site_count)) * 100),
            f"Moving to surface for injection site {site_index}/{site_count}",
        )
        self.controller.goto_axis_position(site.ap, site.ml, site.dv, delay_seconds=0.5,
                                           stop_requested=self.injection_stop_requested.is_set)
        self.controller.wait_for_axis_position(
            site.ap,
            site.ml,
            site.dv,
            tolerance_mm=0.02,
            timeout_seconds=60.0,
            poll_seconds=0.1,
            stop_requested=self.injection_stop_requested.is_set,
        )
        if self.injection_stop_requested.is_set():
            return

        insertion_time_s, retract_time_s = self._insertion_retraction_times(settings)
        movement_total_s = insertion_time_s + retract_time_s
        injection_duration_s = self._main_injection_duration_s(settings)
        active_work_s = max(injection_duration_s, movement_total_s)
        protocol_duration_s = max(active_work_s, 0.1)
        injection_events = self._scheduled_main_injection_events(injection_plan, settings)
        movement_targets = self._protocol_movement_targets(site, settings)
        next_movement_endpoint = 1
        endpoint_step_mm, endpoint_dwell_s = self._slow_axis_step_and_dwell(settings)
        delivered = 0
        event_index = 0
        start_time = time.monotonic()
        last_move_at = 0.0
        while not self.injection_stop_requested.is_set():
            start_time += self._wait_while_injection_paused()
            elapsed = time.monotonic() - start_time
            # Do not skip overshoot/depth endpoints when a UI/syringe call
            # takes longer than a sampling interval.
            while next_movement_endpoint < len(movement_targets) and elapsed >= movement_targets[next_movement_endpoint][0]:
                endpoint_index = next_movement_endpoint
                self.controller.move_axis_to_target(
                    "DV", movement_targets[next_movement_endpoint][1], step_mm=endpoint_step_mm,
                    stop_requested=self.injection_stop_requested.is_set, dwell_seconds=endpoint_dwell_s,
                )
                next_movement_endpoint += 1
                if endpoint_index == 1 and self._confirm_insertion_enabled():
                    keep_running, paused_s = self._confirm_pipette_insertion(
                        movement_targets[endpoint_index][1], settings,
                    )
                    start_time += paused_s
                    if not keep_running:
                        return
            if elapsed >= protocol_duration_s and event_index >= len(injection_events):
                break
            while event_index < len(injection_events) and elapsed >= injection_events[event_index][0]:
                step_nl = injection_events[event_index][1]
                self.ensure_syringe_move_allowed(step_nl, False)
                self.controller.syringe_step(
                    f"{step_nl} nl",
                    up=False,
                    stop_requested=self.injection_stop_requested.is_set,
                )
                self.track_injection_delivery(step_nl)
                delivered += step_nl
                event_index += 1
            target_axis_dv = site.dv
            if movement_targets and elapsed - last_move_at >= 0.05:
                target_axis_dv = self._interpolated_movement_dv(movement_targets, elapsed)
                self.controller.move_axis_to_target(
                    "DV",
                    target_axis_dv,
                    step_mm=5.0,
                    stop_requested=self.injection_stop_requested.is_set,
                    status_callback=None,
                    dwell_seconds=0.002,
                )
                last_move_at = elapsed
            site_fraction = min(1.0, elapsed / protocol_duration_s)
            total_fraction = ((site_index - 1) + site_fraction) / max(1, site_count)
            current_volume = min(delivered, settings.main_volume_nl)
            in_insertion_phase = movement_targets and elapsed < insertion_time_s
            in_retraction_phase = movement_targets and insertion_time_s <= elapsed < movement_total_s
            if in_insertion_phase and current_volume < settings.main_volume_nl:
                self.sequence_step_signal.emit(step_indexes["advance"])
                message = self._format_injection_metrics(
                    max(0.0, min(settings.injection_depth_mm, target_axis_dv-site.dv)), settings.injection_depth_mm,
                    current_volume, settings.main_volume_nl,
                )
            elif in_retraction_phase and current_volume < settings.main_volume_nl:
                self.sequence_step_signal.emit(step_indexes["retract"])
                message = self._format_injection_metrics(
                    max(0.0, min(settings.injection_depth_mm, target_axis_dv-site.dv)), settings.injection_depth_mm,
                    current_volume, settings.main_volume_nl,
                )
            elif current_volume < settings.main_volume_nl:
                self.sequence_step_signal.emit(step_indexes.get("main_injection", step_indexes["retract"]))
                message = self._format_injection_metrics(
                    settings.injection_depth_mm, settings.injection_depth_mm,
                    current_volume, settings.main_volume_nl,
                )
            elif in_insertion_phase:
                self.sequence_step_signal.emit(step_indexes["advance"])
                message = "Inserting pipette"
            elif in_retraction_phase:
                self.sequence_step_signal.emit(step_indexes["retract"])
                message = "Retracting overshoot"
            else:
                message = f"Injection/movement complete at site {site_index}/{site_count}"
            self.injection_progress_signal.emit(
                int(total_fraction * 100),
                message,
            )
            self.injection_site_progress_signal.emit(int(site_fraction * 100))
            time.sleep(0.02)
        if self.injection_stop_requested.is_set():
            return
        # The timed loop may finish between samples. Confirm its final depth
        # before the post-injection hold or surface retraction starts.
        if movement_targets:
            final_step_mm, final_dwell_s = self._slow_axis_step_and_dwell(settings)
            self.controller.move_axis_to_target(
                "DV", movement_targets[-1][1], step_mm=final_step_mm,
                stop_requested=self.injection_stop_requested.is_set, dwell_seconds=final_dwell_s,
            )
        if settings.post_inject_pause_s > 0:
            self.sequence_step_signal.emit(step_indexes["pause"])
            pause_started = time.monotonic()
            while not self.injection_stop_requested.is_set():
                pause_elapsed = time.monotonic() - pause_started
                remaining_s = settings.post_inject_pause_s - pause_elapsed
                if remaining_s <= 0:
                    break
                site_fraction = min(1.0, (active_work_s + pause_elapsed) / (active_work_s + settings.post_inject_pause_s))
                total_fraction = ((site_index - 1) + site_fraction) / max(1, site_count)
                self.injection_progress_signal.emit(
                    int(total_fraction * 100),
                    f"Post-injection pause at site {site_index}/{site_count}: {remaining_s:.1f}s remaining",
                )
                self.injection_site_progress_signal.emit(int(site_fraction * 100))
                time.sleep(0.05)
        if self.injection_stop_requested.is_set():
            return
        self.sequence_step_signal.emit(step_indexes["return"])
        if not self._wait_for_pbs_removal_confirmation():
            return
        self.injection_progress_signal.emit(
            int((site_index / max(1, site_count)) * 100),
            f"Retracting to surface at {settings.insert_retract_speed_um_s:.1f} um/sec for site {site_index}/{site_count}",
        )
        retract_step_mm, retract_dwell_s = self._slow_axis_step_and_dwell(settings)

        def report_retraction_position(_message: str) -> None:
            try:
                position = self.controller.get_current_axis_position()
                detail = f"Retracting {self._injection_dv_position_label(position)}"
                self.injection_progress_signal.emit(
                    int((site_index / max(1, site_count)) * 100), detail,
                )
            except Exception:
                pass

        self.controller.move_axis_to_target(
            "DV",
            site.dv,
            step_mm=retract_step_mm,
            tolerance=0.003,
            stop_requested=self.injection_stop_requested.is_set,
            dwell_seconds=retract_dwell_s,
            status_callback=report_retraction_position,
        )
        if self.injection_stop_requested.is_set():
            return
        above_dv = self._above_surface_dv(site)
        self.injection_progress_signal.emit(
            int((site_index / max(1, site_count)) * 100),
            f"Moving normally to 1 mm above surface for site {site_index}/{site_count}",
        )
        self.controller.goto_axis_position(site.ap, site.ml, above_dv, delay_seconds=0.5,
                                           stop_requested=self.injection_stop_requested.is_set)
        self.controller.wait_for_axis_position(
            site.ap,
            site.ml,
            above_dv,
            tolerance_mm=0.02,
            timeout_seconds=60.0,
            poll_seconds=0.1,
            stop_requested=self.injection_stop_requested.is_set,
        )

    def _scheduled_main_injection_events(
        self,
        plan: list[int],
        settings: InjectionProtocolSettings,
    ) -> list[tuple[float, int]]:
        insertion_time_s, retract_time_s = self._insertion_retraction_times(settings)
        insertion_window_s = insertion_time_s + retract_time_s
        insertion_volume_nl = (settings.insertion_rate_nl_min / 60.0) * insertion_window_s
        delivered = 0
        events: list[tuple[float, int]] = []
        for step_nl in plan:
            delivered += step_nl
            if delivered <= insertion_volume_nl:
                event_time_s = (delivered / max(settings.insertion_rate_nl_min, 0.1)) * 60.0
            else:
                remaining_after_insert_nl = delivered - insertion_volume_nl
                event_time_s = insertion_window_s + (remaining_after_insert_nl / max(settings.main_rate_nl_min, 0.1)) * 60.0
            events.append((event_time_s, step_nl))
        return events

    def _target_injection_site_dv(self, site: InjectionSite, settings: InjectionProtocolSettings) -> float:
        return site.dv + settings.injection_depth_mm

    def _above_surface_dv(self, site: InjectionSite) -> float:
        return site.dv - (self.validation_clearance_mm if getattr(self.controller,"pulsed_protocol",False) else 1.0)

    def _bregma_dv_to_axis(self, bregma_dv: float) -> float:
        """Translate a GUI-Bregma DV value to mechanical Axis DV."""
        return self._bregma_to_axis((0.0, 0.0, bregma_dv))[2]

    def _main_injection_duration_s(self, settings: InjectionProtocolSettings) -> float:
        if getattr(self.controller,"pulsed_protocol",False):
            insertion,retract=self._insertion_retraction_times(settings)
            return max(insertion+retract,pulsed_protocol.insertion_volume(settings)/settings.insertion_rate_nl_min*60)+settings.main_volume_nl/settings.main_rate_nl_min*60
        insertion_time_s, retract_time_s = self._insertion_retraction_times(settings)
        insertion_window_s = insertion_time_s + retract_time_s
        insertion_volume_nl = (settings.insertion_rate_nl_min / 60.0) * insertion_window_s
        remaining_volume_nl = max(0.0, settings.main_volume_nl - insertion_volume_nl)
        main_delivery_s = (remaining_volume_nl / max(settings.main_rate_nl_min, 0.1)) * 60.0
        return insertion_window_s + main_delivery_s

    def _insertion_retraction_times(self, settings: InjectionProtocolSettings) -> tuple[float, float]:
        speed_mm_s = max(settings.insert_retract_speed_um_s / 1000.0, 0.0001)
        insertion_time_s = (settings.injection_depth_mm + settings.overshoot_mm) / speed_mm_s
        retract_time_s = settings.overshoot_mm / speed_mm_s
        return insertion_time_s, retract_time_s

    def _slow_axis_step_and_dwell(self, settings: InjectionProtocolSettings) -> tuple[float, float]:
        step_mm = 0.005
        speed_mm_s = max(settings.insert_retract_speed_um_s / 1000.0, 0.0001)
        return step_mm, step_mm / speed_mm_s

    def _protocol_movement_targets(
        self,
        site: InjectionSite,
        settings: InjectionProtocolSettings,
    ) -> list[tuple[float, float]]:
        insertion_time_s, retract_time_s = self._insertion_retraction_times(settings)
        target_dv = self._target_injection_site_dv(site, settings)
        overshoot_dv = target_dv + settings.overshoot_mm
        targets = [
            (0.0, site.dv),
            (insertion_time_s, overshoot_dv),
            (insertion_time_s + retract_time_s, target_dv),
        ]
        return targets

    def _interpolated_movement_dv(self, targets: list[tuple[float, float]], elapsed_s: float) -> float:
        if elapsed_s <= targets[0][0]:
            return targets[0][1]
        for (start_t, start_dv), (end_t, end_dv) in zip(targets[:-1], targets[1:]):
            if start_t <= elapsed_s <= end_t:
                fraction = 1.0 if math.isclose(start_t, end_t) else (elapsed_s - start_t) / (end_t - start_t)
                return start_dv + fraction * (end_dv - start_dv)
        return targets[-1][1]

    def _wait_while_injection_paused(self) -> float:
        if not self.injection_pause_requested.is_set():
            return 0.0
        paused_at = time.monotonic()
        while self.injection_pause_requested.is_set() and not self.injection_stop_requested.is_set():
            time.sleep(0.05)
        return time.monotonic() - paused_at

    def _confirm_insertion_enabled(self) -> bool:
        checkbox = getattr(self, "confirm_insertion_check", None)
        return bool(checkbox is not None and checkbox.isChecked())

    def _wait_for_insertion_confirmation_choice(self) -> str:
        self.insertion_confirmation_event = threading.Event()
        self.insertion_confirmation_result = "pause"
        self.insertion_confirmation_signal.emit()
        next_alert = 0.0
        while not self.insertion_confirmation_event.wait(timeout=0.1):
            if self.injection_stop_requested.is_set():
                return "stop"
            now = time.monotonic()
            if now >= next_alert:
                # Use the same audible alert as blockage checking while the
                # pipette-insertion confirmation remains unanswered.
                self.beep_signal.emit()
                next_alert = now + 1.0
        return self.insertion_confirmation_result

    def _wait_for_pbs_removal_confirmation(self) -> bool:
        """Pause at the end of injection until PBS has been removed."""
        if self.injection_stop_requested.is_set():
            return False
        self.pbs_removal_confirmation_event = threading.Event()
        self.pbs_removal_confirmation_result = "pause"
        self.pbs_removal_confirmation_signal.emit()
        while not self.pbs_removal_confirmation_event.wait(timeout=0.1):
            if self.injection_stop_requested.is_set():
                return False
        return self.pbs_removal_confirmation_result == "confirm"

    def _confirm_pipette_insertion(self, planned_target_dv: float, settings: InjectionProtocolSettings) -> tuple[bool, float]:
        """Confirm visible insertion, optionally probing deeper in 50 µm steps."""
        started = time.monotonic()
        extra_mm = 0.0
        step_mm, dwell_s = self._slow_axis_step_and_dwell(settings)
        # Announce the start of insertion with a short double audible alert.
        self.beep_signal.emit()
        self.beep_signal.emit()
        while not self.injection_stop_requested.is_set():
            result = self._wait_for_insertion_confirmation_choice()
            if result == "stop":
                break
            if result == "increase":
                extra_mm += 0.05
                self.injection_progress_signal.emit(
                    0, f"Inserting pipette an extra {extra_mm * 1000:.0f} µm",
                )
                self.controller.move_axis_to_target(
                    "DV", planned_target_dv + extra_mm,
                    step_mm=step_mm, stop_requested=self.injection_stop_requested.is_set,
                    dwell_seconds=dwell_s,
                )
                continue
            if result == "confirm":
                if extra_mm:
                    self.injection_progress_signal.emit(0, "Retracting extra insertion")
                    self.controller.move_axis_to_target(
                        "DV", planned_target_dv, step_mm=step_mm,
                        stop_requested=self.injection_stop_requested.is_set, dwell_seconds=dwell_s,
                    )
                return not self.injection_stop_requested.is_set(), time.monotonic() - started
            if extra_mm:
                self.injection_progress_signal.emit(0, "Retracting extra insertion before pause")
                self.controller.move_axis_to_target(
                    "DV", planned_target_dv, step_mm=step_mm,
                    stop_requested=self.injection_stop_requested.is_set, dwell_seconds=dwell_s,
                )
                extra_mm = 0.0
            if self.injection_stop_requested.is_set():
                break
            self.injection_pause_requested.set()
            self.injection_pause_state_signal.emit(True)
            while self.injection_pause_requested.is_set() and not self.injection_stop_requested.is_set():
                time.sleep(0.05)
        return False, time.monotonic() - started

    def set_injection_paused_ui(self, paused: bool) -> None:
        if not hasattr(self, "start_injection_btn"):
            return
        self.start_injection_btn.setText("Resume" if paused else "Pause")
        self.set_status("Injection paused" if paused else "Injection resumed")

    def _run_block_test(
        self,
        site: InjectionSite,
        settings: InjectionProtocolSettings,
        test_volume_nl: int,
        overall_progress_percent: int = 0,
        site_number: int | None = None,
    ) -> bool:
        # A blockage check is part of the current site, not the whole sequence.
        # Keep the overall bar at the completed-site fraction instead of
        # reporting 100% while later sites are still pending.
        progress = max(0, min(99, int(overall_progress_percent)))
        blocked_was_reported = False
        self.injection_progress_signal.emit(progress, "Retracting pipette")
        above_dv = self._above_surface_dv(site)
        self.controller.goto_axis_position(site.ap, site.ml, above_dv, delay_seconds=0.5,
                                           stop_requested=self.injection_stop_requested.is_set)
        self.controller.wait_for_axis_position(
            site.ap,
            site.ml,
            above_dv,
            tolerance_mm=0.02,
            timeout_seconds=60.0,
            poll_seconds=0.1,
            stop_requested=self.injection_stop_requested.is_set,
        )
        while not self.injection_stop_requested.is_set():
            self.beep_signal.emit()
            if getattr(self.controller,"pulsed_protocol",False):
                self.controller.validate_piston_steps(self.controller.syringe_volume_steps(test_volume_nl,False))
            for remaining in range(5, 0, -1):
                if self.injection_stop_requested.is_set():
                    return False
                self.injection_progress_signal.emit(progress, f"Verifying no blockage in {remaining}s")
                time.sleep(1.0)
            for step_nl in self._injection_step_plan(test_volume_nl):
                if self.injection_stop_requested.is_set():
                    return False
                self.injection_progress_signal.emit(progress, f"Verifying no blockage (test volume = {step_nl} nl)")
                self.ensure_syringe_move_allowed(step_nl, False)
                callbacks={"on_completed":self.syringe_position_signal.emit} if getattr(self.controller,"direct_api",False) else {}
                self.controller.syringe_step(
                    f"{step_nl} nl",
                    up=False,
                    stop_requested=self.injection_stop_requested.is_set,
                    **callbacks,
                )
                self.track_injection_delivery(step_nl)
            self.block_prompt_event = threading.Event()
            self.block_prompt_result = "clear"
            self.block_prompt_signal.emit()
            while not self.injection_stop_requested.is_set():
                if self.block_prompt_event.wait(timeout=0.1):
                    break
            if self.injection_stop_requested.is_set():
                return False
            if self.block_prompt_result == "clear":
                self.injection_progress_signal.emit(progress, "Blockage test confirmed clear")
                if not blocked_was_reported or site_number is None:
                    return False
                self.repeat_injection_site_event = threading.Event()
                self.repeat_injection_site_result = False
                self.repeat_injection_site_signal.emit(site_number)
                while not self.injection_stop_requested.is_set():
                    if self.repeat_injection_site_event.wait(timeout=0.1):
                        break
                return bool(
                    not self.injection_stop_requested.is_set()
                    and self.repeat_injection_site_result
                )
            if self.block_prompt_result == "retest":
                blocked_was_reported = True
                self.injection_progress_signal.emit(progress, "Repeating blockage test injection")
                continue
            self.injection_stop_requested.set()
            self.injection_progress_signal.emit(progress, "Sequence stopped after blockage test")
            return False
        return False

    def _ensure_repeat_site_capacity(
        self,
        settings: InjectionProtocolSettings,
        test_volume_nl: int,
        check_blocked: bool,
    ) -> None:
        if getattr(self.controller,"pulsed_protocol",False):
            insertion_volume_nl = pulsed_protocol.insertion_volume(settings)
        else:
            insertion_time_s, retract_time_s = self._insertion_retraction_times(settings)
            insertion_volume_nl = settings.insertion_rate_nl_min * (insertion_time_s + retract_time_s) / 60.0
        repeat_volume_nl = settings.main_volume_nl + insertion_volume_nl
        if check_blocked:
            repeat_volume_nl += test_volume_nl
        self.ensure_total_syringe_capacity(repeat_volume_nl)

    def set_injection_progress(self, percent: int, message: str) -> None:
        self.injection_progress.setValue(max(0, min(100, percent)))
        if message.lower().startswith("retracting dv "):
            site_count = max(1, int(getattr(self, "injection_status_site_count", 1)))
            site_index = max(0, min(site_count - 1, int(getattr(self, "injection_status_site_index", 0))))
            self.set_status(f"Injection {site_index + 1}/{site_count}: {message}")
            return
        if "µm" in message and "nL" in message:
            site_count = max(1, int(getattr(self, "injection_status_site_count", 1)))
            site_index = max(0, min(site_count - 1, int(getattr(self, "injection_status_site_index", 0))))
            self.set_status(f"Injection {site_index + 1}/{site_count}: {message}")
            return
        operation = self._injection_operation_label(message)
        site_count = max(1, int(getattr(self, "injection_status_site_count", 1)))
        site_index = max(0, min(site_count - 1, int(getattr(self, "injection_status_site_index", 0))))
        self.set_status(f"Injection {site_index + 1}/{site_count}: {operation}")

    def _injection_dv_position_label(self, axis_position: tuple[float, float, float]) -> str:
        """Format the current DV location in the GUI's Bregma frame when available."""
        try:
            _ap, _ml, dv = self._axis_to_bregma(tuple(float(value) for value in axis_position))
            frame = "Bregma"
        except Exception:
            dv = float(axis_position[2])
            frame = "Axis"
        return f"DV {dv:.2f} mm ({frame})"

    @staticmethod
    def _format_injection_metrics(
        inserted_mm: float, insertion_target_mm: float, delivered_nl: int, target_nl: int
    ) -> str:
        depth_um = max(0.0, float(inserted_mm) * 1000.0)
        depth_percent = min(
            100.0,
            max(0.0, float(inserted_mm) / max(0.000001, float(insertion_target_mm)) * 100.0),
        )
        volume_percent = min(100.0, max(0.0, int(delivered_nl) / max(1, int(target_nl)) * 100.0))
        return (
            f"Inserting {depth_um:.0f} µm ({depth_percent:.0f}%); "
            f"injecting volume {int(delivered_nl)}/{int(target_nl)} nL ({volume_percent:.0f}%)"
        )

    @staticmethod
    def _injection_operation_label(message: str) -> str:
        """Translate implementation details into a brief user-facing phase."""
        phase = str(message).lower().replace("_", " ")
        if "repeating injection at site" in phase:
            return "Repeating site"
        if "block" in phase or "verifying no blockage" in phase:
            return "Checking blockage"
        if "insertion" in phase:
            return "Injecting volume"
        if "main" in phase or "injecting" in phase:
            return "Injecting volume"
        if "hold" in phase or "pause" in phase:
            return "Waiting after injection"
        if "retract" in phase or "return" in phase:
            return "Retracting pipette"
        if "insert" in phase or "advance" in phase:
            return "Inserting pipette"
        if "approach" in phase or "moving to" in phase or "surface" in phase:
            return "Moving to site"
        if "complete" in phase:
            return "Finishing site"
        return "Working at site"

    def set_injection_site_progress(self, percent: int) -> None:
        self.injection_site_progress.setValue(max(0, min(100, percent)))

    def set_active_sequence_step(self, row: int) -> None:
        if not hasattr(self, "sequence_steps_list"):
            return
        for index in range(self.sequence_steps_list.count()):
            item = self.sequence_steps_list.item(index)
            font = item.font()
            if font.pointSize() <= 0:
                font.setPointSize(8)
            font.setBold(index == row)
            item.setFont(font)
        if 0 <= row < self.sequence_steps_list.count():
            self.sequence_steps_list.setCurrentRow(row)
            self.sequence_steps_list.scrollToItem(self.sequence_steps_list.item(row))
        else:
            self.sequence_steps_list.clearSelection()
            self.sequence_steps_list.setCurrentRow(-1)

    def set_active_injection_site(self, row: int) -> None:
        if row >= 0:
            self.injection_status_site_index = row
        if not hasattr(self, "injection_sites_list"):
            return
        for index in range(self.injection_sites_list.count()):
            item = self.injection_sites_list.item(index)
            font = item.font()
            if font.pointSize() <= 0:
                font.setPointSize(9)
            font.setBold(index == row)
            item.setFont(font)
        if 0 <= row < self.injection_sites_list.count():
            self.injection_sites_list.setCurrentRow(row)
            self.injection_sites_list.scrollToItem(self.injection_sites_list.item(row))
        else:
            self.injection_sites_list.clearSelection()
            self.injection_sites_list.setCurrentRow(-1)

    def finish_injection(self, message: str) -> None:
        self.event_log.write("injection.sequence_finished", outcome=message)
        for record in self.injection_export_records[self._active_injection_record_start:]:
            record["outcome"] = message
        self._write_session_log()
        self.set_injection_sequence_controls_active(False)
        self.set_active_sequence_step(-1)
        self.set_active_injection_site(-1)
        display_message = "Sequence complete" if message == "Injection protocol complete" else message
        self.set_status(display_message)
        self.start_injection_btn.setEnabled(True)
        self.start_injection_btn.setText("Start Injection Sequence")
        if message in ("Injection complete", "Injection protocol complete"):
            self.injection_progress.setValue(100)
            self.injection_site_progress.setValue(100)
        self.injection_pause_requested.clear()
        self.injection_stop_requested.clear()
        self.injection_thread = None

    def show_block_prompt(self) -> None:
        def exec_with_alert(box: QMessageBox) -> None:
            alert_timer = QTimer(box)
            alert_timer.timeout.connect(QApplication.beep)
            QApplication.beep()
            alert_timer.start(900)
            try:
                box.exec()
            finally:
                alert_timer.stop()

        result = "clear"
        box = QMessageBox(self)
        box.setWindowTitle("Blockage Check")
        box.setText("Is the test injection confirmed not blocked?")
        clear_button = box.addButton("Not blocked", QMessageBox.AcceptRole)
        blocked_button = box.addButton("Blocked", QMessageBox.RejectRole)
        box.setDefaultButton(clear_button)
        exec_with_alert(box)
        if box.clickedButton() == blocked_button:
            retry_box = QMessageBox(self)
            retry_box.setWindowTitle("Blockage Check")
            retry_box.setText("Blocked reported. Do another test injection?")
            retry_button = retry_box.addButton("Another test", QMessageBox.AcceptRole)
            stop_button = retry_box.addButton("No", QMessageBox.RejectRole)
            retry_box.setDefaultButton(retry_button)
            exec_with_alert(retry_box)
            result = "retest" if retry_box.clickedButton() == retry_button else "stop"
        self.block_prompt_result = result
        if self.block_prompt_event is not None:
            self.block_prompt_event.set()

    def show_repeat_injection_site_prompt(self, site_number: int) -> None:
        box = QMessageBox(self)
        box.setWindowTitle("Repeat Injection Site?")
        box.setText(
            f"The pipette is now clear. Return to site {site_number} and repeat its injection? "
            "This repeats the planned insertion and injection volume."
        )
        repeat_button = box.addButton("Repeat Site", QMessageBox.AcceptRole)
        continue_button = box.addButton("Continue", QMessageBox.RejectRole)
        box.setDefaultButton(continue_button)
        box.exec()
        self.repeat_injection_site_result = box.clickedButton() == repeat_button
        if self.repeat_injection_site_event is not None:
            self.repeat_injection_site_event.set()

    def show_insertion_confirmation(self) -> None:
        result = "pause"
        box = QMessageBox(self)
        box.setWindowTitle("Confirm Pipette Insertion")
        box.setText(
            "Is the pipette visibly inserted at the planned depth?\n\n"
            "If yes, add PBS to the well before continuing."
        )
        confirm_button = box.addButton("Yes", QMessageBox.AcceptRole)
        increase_button = box.addButton("Increase overshoot by 50 µm", QMessageBox.ActionRole)
        box.addButton("Cancel / Pause", QMessageBox.RejectRole)
        box.setDefaultButton(confirm_button)
        box.exec()
        if box.clickedButton() == confirm_button:
            result = "confirm"
        elif box.clickedButton() == increase_button:
            result = "increase"
        self.insertion_confirmation_result = result
        if self.insertion_confirmation_event is not None:
            self.insertion_confirmation_event.set()

    def show_pbs_removal_confirmation(self) -> None:
        box = QMessageBox(self)
        box.setWindowTitle("Remove PBS before retraction")
        box.setText(
            "The injection is complete and the pipette is about to retract.\n\n"
            "Remove the PBS from the well, then confirm to continue retracting."
        )
        continue_button = box.addButton("PBS removed — Continue", QMessageBox.AcceptRole)
        box.addButton("Cancel / Pause", QMessageBox.RejectRole)
        box.setDefaultButton(continue_button)
        box.exec()
        self.pbs_removal_confirmation_result = (
            "confirm" if box.clickedButton() is continue_button else "pause"
        )
        if self.pbs_removal_confirmation_event is not None:
            self.pbs_removal_confirmation_event.set()

    def _is_blue_plunger_pixel(self, image: QImage, x: int, y: int) -> bool:
        color = image.pixelColor(x, y)
        red = color.red()
        green = color.green()
        blue = color.blue()
        return blue > 120 and blue > red * 1.5 and blue > green * 1.2

    def _normalized_blue_mask(
        self, image: QImage, x_start: int, x_end: int, y_start: int, y_end: int
    ) -> set[tuple[int, int]]:
        source_width = max(1, x_end - x_start + 1)
        source_height = max(1, y_end - y_start + 1)
        mask: set[tuple[int, int]] = set()
        for y in range(y_start, y_end + 1):
            for x in range(x_start, x_end + 1):
                if self._is_blue_plunger_pixel(image, x, y):
                    nx = min(11, int((x - x_start) * 12 / source_width))
                    ny = min(17, int((y - y_start) * 18 / source_height))
                    mask.add((nx, ny))
        return mask

    def _plunger_digit_templates(self) -> list[tuple[str, set[tuple[int, int]]]]:
        templates = getattr(self, "_cached_plunger_digit_templates", None)
        if templates is not None:
            return templates

        templates = []
        self._cached_plunger_digit_templates = templates
        return templates

    def _recognize_plunger_digit(self, image: QImage, x_start: int, x_end: int, y_start: int, y_end: int) -> str | None:
        mask = self._normalized_blue_mask(image, x_start, x_end, y_start, y_end)
        if not mask:
            return None

        best_digit = None
        best_score = 0.0
        for digit, template in self._plunger_digit_templates():
            overlap = len(mask & template)
            total = len(mask | template)
            if total <= 0:
                continue
            score = overlap / total
            if score > best_score:
                best_score = score
                best_digit = digit
        if best_score < 0.22:
            return None
        return best_digit

    def _blue_digit_groups(self, image: QImage) -> list[tuple[int, int, int, int]]:
        image_width = image.width()
        image_height = image.height()
        y_start = max(0, int(image_height * 0.80))
        y_end = image_height - 1

        blue_columns: list[int] = []
        for x in range(image_width):
            hits = 0
            for y in range(y_start, y_end + 1):
                if self._is_blue_plunger_pixel(image, x, y):
                    hits += 1
            if hits >= 2:
                blue_columns.append(x)
        if not blue_columns:
            return []

        groups: list[tuple[int, int]] = []
        group_start = blue_columns[0]
        previous = blue_columns[0]
        for x in blue_columns[1:]:
            if x - previous > 2:
                groups.append((group_start, previous))
                group_start = x
            previous = x
        groups.append((group_start, previous))

        digit_groups: list[tuple[int, int, int, int]] = []
        for x0, x1 in groups:
            if x1 - x0 < 2:
                continue
            ys: list[int] = []
            for y in range(y_start, y_end + 1):
                for x in range(x0, x1 + 1):
                    if self._is_blue_plunger_pixel(image, x, y):
                        ys.append(y)
            if not ys:
                continue
            if max(ys) - min(ys) < 5:
                continue
            digit_groups.append((x0, x1, min(ys), max(ys)))
        return digit_groups

    def _read_plunger_text_from_image(self, image: QImage) -> float | None:
        digits: list[str] = []
        for x0, x1, y0, y1 in self._blue_digit_groups(image):
            digit = self._recognize_plunger_digit(image, x0, x1, y0, y1)
            if digit is None:
                return None
            digits.append(digit)

        if not digits:
            return None
        value = int("".join(digits))
        if 0 <= value <= 5000:
            return float(value)
        return None

    def _plunger_gauge_capture_context(self) -> tuple[QImage, dict[str, object]] | None:
        rect = self.controller.get_mmc_depth_gauge_rect()
        if rect is None:
            return None
        left, top, width, height = rect
        center = QPoint(left + width // 2, top + height // 2)
        screen = QApplication.screenAt(center) or QApplication.primaryScreen()
        if screen is None:
            return None
        dpr = max(1.0, float(screen.devicePixelRatio()))
        logical_left = int(round(left / dpr))
        logical_top = int(round(top / dpr))
        logical_width = max(1, int(round(width / dpr)))
        logical_height = max(1, int(round(height / dpr)))
        image = None
        capture_method = "screen"
        pixmap = screen.grabWindow(0, logical_left, logical_top, logical_width, logical_height)
        if not pixmap.isNull():
            screen_image = pixmap.toImage()
            if screen_image.width() > 1 and screen_image.height() > 1 and self._blue_digit_groups(screen_image):
                image = screen_image

        if image is None:
            hwnd = self.controller.get_mmc_depth_gauge_handle()
            if hwnd is not None:
                image = self._capture_window_with_print_window(hwnd, width, height)
                capture_method = "print_window"

        if image is None or image.width() <= 1 or image.height() <= 1:
            return None
        return (
            image,
            {
                "gauge_rect_physical": rect,
                "capture_rect_logical": (logical_left, logical_top, logical_width, logical_height),
                "screen_name": screen.name(),
                "screen_geometry": (
                    screen.geometry().x(),
                    screen.geometry().y(),
                    screen.geometry().width(),
                    screen.geometry().height(),
                ),
                "device_pixel_ratio": dpr,
                "capture_method": capture_method,
            },
        )

    def _capture_plunger_gauge_image(self) -> QImage | None:
        context = self._plunger_gauge_capture_context()
        if context is None:
            return None
        image, _metadata = context
        return image

    def _capture_window_with_print_window(self, hwnd: int, width: int, height: int) -> QImage | None:
        window_dc = user32.GetDC(hwnd)
        if not window_dc:
            return None
        memory_dc = gdi32.CreateCompatibleDC(window_dc)
        bitmap = gdi32.CreateCompatibleBitmap(window_dc, width, height)
        if not memory_dc or not bitmap:
            if bitmap:
                gdi32.DeleteObject(bitmap)
            if memory_dc:
                gdi32.DeleteDC(memory_dc)
            user32.ReleaseDC(hwnd, window_dc)
            return None
        old_object = gdi32.SelectObject(memory_dc, bitmap)
        try:
            if not user32.PrintWindow(hwnd, memory_dc, PW_RENDERFULLCONTENT):
                return None
            bitmap_info = BITMAPINFO()
            bitmap_info.bmiHeader.biSize = ctypes.sizeof(BITMAPINFOHEADER)
            bitmap_info.bmiHeader.biWidth = width
            bitmap_info.bmiHeader.biHeight = -height
            bitmap_info.bmiHeader.biPlanes = 1
            bitmap_info.bmiHeader.biBitCount = 32
            bitmap_info.bmiHeader.biCompression = BI_RGB
            buffer_size = width * height * 4
            buffer = (ctypes.c_ubyte * buffer_size)()
            rows = gdi32.GetDIBits(
                memory_dc,
                bitmap,
                0,
                height,
                ctypes.cast(buffer, ctypes.c_void_p),
                ctypes.byref(bitmap_info),
                DIB_RGB_COLORS,
            )
            if rows == 0:
                return None
            image = QImage(bytes(buffer), width, height, QImage.Format_BGRA8888)
            return image.copy()
        finally:
            if old_object:
                gdi32.SelectObject(memory_dc, old_object)
            gdi32.DeleteObject(bitmap)
            gdi32.DeleteDC(memory_dc)
            user32.ReleaseDC(hwnd, window_dc)

    def _blue_filtered_plunger_image(self, image: QImage) -> QImage:
        filtered = QImage(image.size(), QImage.Format_ARGB32)
        filtered.fill(QColor("#ffffff"))
        for y in range(image.height()):
            for x in range(image.width()):
                if self._is_blue_plunger_pixel(image, x, y):
                    filtered.setPixelColor(x, y, image.pixelColor(x, y))
        return filtered

    def save_plunger_debug_capture(self) -> None:
        try:
            context = self._plunger_gauge_capture_context()
            if context is None:
                raise StereoDriveError("Could not capture MMCDepth plunger gauge.")
            image, metadata = context
            filtered = self._blue_filtered_plunger_image(image)
            value = self._read_plunger_text_from_image(image)
            output_dir = Path(__file__).resolve().parent
            raw_path = output_dir / "plunger_debug_raw.png"
            filtered_path = output_dir / "plunger_debug_filtered.png"
            value_path = output_dir / "plunger_debug_value.txt"
            image.save(str(raw_path))
            filtered.save(str(filtered_path))
            value_text = "--" if value is None else f"{value:.0f}"
            value_path.write_text(
                "\n".join(
                    [
                        f"detected_value_nl={value_text}",
                        f"gauge_rect_physical={metadata['gauge_rect_physical']}",
                        f"capture_rect_logical={metadata['capture_rect_logical']}",
                        f"screen_name={metadata['screen_name']}",
                        f"screen_geometry={metadata['screen_geometry']}",
                        f"device_pixel_ratio={metadata['device_pixel_ratio']}",
                        f"capture_method={metadata['capture_method']}",
                        f"digit_groups={self._blue_digit_groups(image)}",
                        f"capture_size={image.width()}x{image.height()}",
                    ]
                )
                + "\n",
                encoding="utf-8",
            )
            self.set_status(
                f"Saved plunger debug capture: {raw_path.name}, {filtered_path.name}; detected {value_text} nl."
            )
        except Exception as exc:
            QMessageBox.critical(self, "Plunger Debug", str(exc))

    def save_calibrate_dialog_debug(self) -> None:
        try:
            snapshot = self.controller.get_injectomate_calibrate_snapshot()
            output_dir = Path(__file__).resolve().parent
            json_path = output_dir / "injectomate_calibrate_debug.json"
            text_path = output_dir / "injectomate_calibrate_values.txt"
            json_path.write_text(json.dumps(snapshot, indent=2), encoding="utf-8")
            candidates = snapshot.get("numeric_candidates", [])
            lines = ["numeric_candidates:"]
            for candidate in candidates:
                lines.append(
                    "value={value} control_id={control_id} class={class_name} text={text!r} rect=({left},{top},{right},{bottom})".format(
                        **candidate
                    )
                )
            text_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
            self.set_status(f"Saved calibrate dialog debug: {json_path.name}, {text_path.name}.")
        except Exception as exc:
            QMessageBox.critical(self, "Calibrate Debug", str(exc))

    def read_plunger_gauge_from_screen(self) -> float | None:
        try:
            image = self._capture_plunger_gauge_image()
            if image is None:
                return None
            return self._read_plunger_text_from_image(image)
        except Exception:
            return None

    def refresh_live_position(self) -> None:
        if (self.validation_move_active or getattr(self, "_drill_auto_stop_pending", False)
                or getattr(self, "_auto_stop_recovery_pending", False)):
            return
        try:
            estimated = self._estimated_move
            if estimated is not None and self._keyboard_move_active:
                fraction = min(1.0, (time.monotonic() - estimated["started"]) / estimated["duration"])
                position = list(estimated["start"])
                index = ("AP", "ML", "DV").index(estimated["axis"])
                position[index] = estimated["start"][index] + (estimated["target"][index] - estimated["start"][index]) * fraction
                ap, ml, dv = position
            else:
                # The direct controller returns motor-derived live telemetry
                # during a move. Keep the readouts and map cursor following the
                # tool during automated craniotomy and injection operations too.
                axis_position = self.controller.get_current_axis_position()
                if self.coordinate_mode == "bregma" and self.bregma_axis is not None:
                    ap, ml, dv = self._axis_to_bregma(axis_position)
                else:
                    ap, ml, dv = axis_position
            display_text = (f"{ap:.2f}", f"{ml:.2f}", f"{dv:.2f}")
            self._last_live_position = (float(ap), float(ml), float(dv))
            if display_text != self._last_live_display_text:
                self.current_ap_label.setText(display_text[0])
                self.current_ml_label.setText(display_text[1])
                self.current_dv_label.setText(display_text[2])
                self._last_live_display_text = display_text
            map_position = (float(ml), float(ap))
            now = time.monotonic()
            map_changed = (
                self._last_live_map_position is None
                or max(abs(map_position[i] - self._last_live_map_position[i]) for i in range(2)) >= 0.001
            )
            if (self.seeds or self.injection_sites or self.top_view.overlay_image is not None) and map_changed and now - self._last_live_redraw_at >= 0.08:
                self.redraw_views(current_point=map_position)
                self._last_live_map_position = map_position
                self._last_live_redraw_at = now
        except Exception as exc:
            if getattr(self.controller, "direct_api", False):
                self.set_syringe_position(None)
                # USB status/impedance reads share the controller gate with
                # position reads. A short-lived contention is not a loss of
                # position, so retain the last verified display until the
                # next successful sample instead of flashing all axes to dashes.
                if "Controller busy" in str(exc) and self._last_live_position is not None:
                    self.event_log.write("position.read_deferred", reason=str(exc))
                    return
                for label in (self.current_ap_label, self.current_ml_label, self.current_dv_label):
                    label.setText("—")
                for view in (self.top_view, self.injection_sites_view):
                    view.current_point = None
                    view.update()
                self.event_log.write("position.read_failed", error_type=type(exc).__name__, error=str(exc))
            self.set_status(str(exc))

    def _set_validation_move_position(self, axis_position: object) -> None:
        if not isinstance(axis_position, tuple) or len(axis_position) != 3:
            return
        ap, ml, dv = (float(axis_position[0]), float(axis_position[1]), float(axis_position[2]))
        if self.coordinate_mode == "bregma" and self.bregma_axis is not None:
            ap, ml, dv = self._axis_to_bregma((ap, ml, dv))
        self.current_ap_label.setText(f"{ap:.2f}")
        self.current_ml_label.setText(f"{ml:.2f}")
        self.current_dv_label.setText(f"{dv:.2f}")
        self.redraw_views(current_point=(ml, ap))

    def select_overlay(self) -> None:
        path = self.overlay_combo.currentData()
        image = QImage(path) if path else None
        calibration = None
        if path:
            metadata_path = Path(path).with_suffix(".json")
            try:
                calibration = json.loads(metadata_path.read_text(encoding="utf-8")).get("calibration", {})
            except (OSError, ValueError, json.JSONDecodeError):
                calibration = None
        self.top_view.set_overlay_image(image, calibration)
        if hasattr(self, "injection_sites_view"):
            self.injection_sites_view.set_overlay_image(image, calibration)
        self.set_status("Overlay cleared." if not path else f"Overlay selected: {Path(path).name}")
        self.refresh_live_position()

    def generate_seeds(self) -> None:
        if not self._require_idle("Craniotomy"):
            return
        try:
            ap, ml, current_dv = self.get_bregma_position()
            self.mid_ap.setValue(ap)
            self.mid_ml.setValue(ml)
            if self.craniotomy_center_dv is None:
                self.craniotomy_center_dv = current_dv
                self.mid_dv.setValue(current_dv)
            diameter = self.diameter.value()
            seed_count = self.seed_count.value()
            if diameter <= 0:
                raise StereoDriveError("Diameter must be greater than zero.")
            radius = diameter / 2.0
            mid_ap = self.mid_ap.value()
            mid_ml = self.mid_ml.value()
            self.seeds = []
            self.craniotomy_coordinate_system = "bregma"
            for index in range(seed_count):
                theta = 2.0 * math.pi * index / seed_count
                self.seeds.append(
                    SeedPoint(
                        index=index,
                        angle_deg=math.degrees(theta),
                        ap=mid_ap + radius * math.cos(theta),
                        ml=mid_ml + radius * math.sin(theta),
                    )
                )
            self.current_seed_index = 0
            self.trajectory = self._flat_circle_trajectory(mid_ap, mid_ml, radius)
            self.craniotomy_surface_validated = [False] * len(self.trajectory)
            self.selected_craniotomy_point_index = 0 if self.seeds else None
            self.current_seed_spin.blockSignals(True)
            self.current_seed_spin.setRange(1, len(self.seeds))
            self.current_seed_spin.setValue(1)
            self.current_seed_spin.blockSignals(False)
            self.update_seed_selector_label()
            self.drill_completed_points = 0
            self.drilled_depths = [0.0] * len(self.trajectory)
            self.frozen_points = [False] * len(self.trajectory)
            self._ensure_borehole_state(reset=True)
            self.current_target_depth_mm = self._initial_target_depth()
            self.active_surface_dv = None
            self.active_depth_ratio = None
            self.active_drill_depth_mm = None
            self.drilling_paused = False
            self.drill_pause_requested.clear()
            self.drill_stop_requested.clear()
            self.start_round_btn.setText("Start")
            if self.freeze_draw_btn.isChecked():
                self.freeze_draw_btn.setChecked(False)
            if self.unfreeze_draw_btn.isChecked():
                self.unfreeze_draw_btn.setChecked(False)
            self.update_current_target_depth_label()
            self._zoom_craniotomy_to_mid_range()
            self.refresh_craniotomy_points_list()
            self.set_status(f"Generated {seed_count} seed points from current AP/ML midpoint.")
            reply = QMessageBox.question(
                self,
                "Move to First Seed",
                "Move to the first seed now so you can find the skull surface before setting the seed surfaces?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.Yes,
            )
            if reply == QMessageBox.Yes:
                # The surface workflow performs the safe move above the first
                # seed, opens the adjustment dialog, and then advances through
                # the remaining seeds. Starting it here avoids leaving the
                # user at the first seed without entering the capture flow.
                self.set_selected_craniotomy_surface()
        except Exception as exc:
            QMessageBox.critical(self, "Craniotomy", str(exc))

    def set_craniotomy_center(self) -> None:
        if not self._require_idle("Craniotomy Center"):
            return
        try:
            position = self.get_bregma_position()
            self.mid_ap.setValue(position[0])
            self.mid_ml.setValue(position[1])
            self.craniotomy_center_dv = float(position[2])
            self.mid_dv.setValue(position[2])
            self.update_coordinate_mode_buttons()
            self._write_session_log()
            self._zoom_craniotomy_to_mid_range()
            self.set_status(f"Craniotomy center set to AP {position[0]:.2f}, ML {position[1]:.2f}, DV {position[2]:.2f}.")
        except Exception as exc:
            QMessageBox.critical(self, "Craniotomy", str(exc))

    def set_zoom_mode(self, index: int) -> None:
        self.top_view.reset_navigation()
        self.top_view.set_zoom_level({0: 1.0, 1: 0.5, 2: 0.0}.get(index, 1.0))
        self.redraw_views()

    def _zoom_craniotomy_to_mid_range(
        self, *, current_point: tuple[float, float] | None = None
    ) -> None:
        self.zoom_mode_combo.blockSignals(True)
        self.zoom_mode_combo.setCurrentIndex(1)
        self.zoom_mode_combo.blockSignals(False)
        self.top_view.reset_navigation()
        self.top_view.set_zoom_level(0.5)
        self.redraw_views(current_point=current_point)

    def set_injection_sites_zoom_mode(self, index: int) -> None:
        self.injection_sites_view.reset_navigation()
        self.injection_sites_view.set_zoom_level(0.0 if index == 2 else 1.0)
        self.redraw_views()

    def move_to_map_location(self, ml: float, ap: float) -> None:
        if self.nudge_all_sites_active:
            self.set_status("Disable Nudge Sites mode before moving the manipulator from the map.")
            return
        if not self._require_idle("Map Move"):
            return
        answer = QMessageBox.question(
            self, "Move to Map Location",
            f"Move to AP {ap:.2f}, ML {ml:.2f}? The drill will first move 0.5 mm above the reference DV.",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        try:
            axis_position = self.controller.get_current_axis_position()
            if self.coordinate_mode == "bregma" and self.bregma_axis is not None:
                target = self._bregma_to_axis((ap, ml, 0.0))
                safe = self._bregma_to_axis((ap, ml, -0.5))
                safe_message = "Moving to the site 0.5 mm above Bregma DV zero. Waiting for StereoDrive to report arrival…"
            else:
                target = (ap, ml, axis_position[2])
                safe = (target[0], target[1], target[2] - 0.5)
                safe_message = "Moving to the site 0.5 mm above the current DV position. Waiting for StereoDrive to report arrival…"
            def stage_message(description: str, position: tuple[float, float, float]) -> str:
                return (
                    f"{description}\n\nWaiting for Axis AP {position[0]:.2f} mm, "
                    f"ML {position[1]:.2f} mm, DV {position[2]:.2f} mm."
                )

            path = self._axis_clearance_path(target, safe[2])
            if not self._move_through_axis_positions_with_progress(
                path,
                title="Moving to Map Location",
                message=stage_message(safe_message, safe),
                stage_messages=[
                    "Retracting vertically before lateral travel.",
                    stage_message(safe_message, safe),
                    stage_message("Moving to the selected map location.", target),
                ],
            ):
                return
            self.set_status(f"Moved to map location AP {ap:.2f}, ML {ml:.2f}.")
        except Exception as exc:
            QMessageBox.critical(self, "Map Move", str(exc))

    def current_ap_label_value(self) -> float:
        return float(self.current_ap_label.text())

    def current_ml_label_value(self) -> float:
        return float(self.current_ml_label.text())

    def _flat_circle_trajectory(self, mid_ap: float, mid_ml: float, radius: float) -> list[tuple[float, float, float]]:
        point_count = self.trajectory_points.value()
        return [
            (
                mid_ap + radius * math.cos(2.0 * math.pi * idx / point_count),
                mid_ml + radius * math.sin(2.0 * math.pi * idx / point_count),
                0.0,
            )
            for idx in range(point_count + 1)
        ]

    def _initial_target_depth(self) -> float:
        return min(max(self.depth_per_round.value(), 0.0), self.drill_depth.value())

    def update_current_target_depth_label(self) -> None:
        self.current_target_depth_label.setText(f"Current Target Depth: {self.current_target_depth_mm:.3f} mm")

    def change_current_target_depth(self) -> None:
        max_depth = max(0.0, self.drill_depth.value())
        dialog = QDialog(self)
        dialog.setWindowTitle("Set Target Depth")
        layout = QGridLayout(dialog)
        layout.addWidget(QLabel("Target drilling depth (mm)"), 0, 0)
        depth_box = QLineEdit(f"{self.current_target_depth_mm:.3f}")
        layout.addWidget(depth_box, 0, 1)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons, 1, 0, 1, 2)
        if dialog.exec() != QDialog.Accepted:
            return
        try:
            value = float(depth_box.text())
        except ValueError:
            QMessageBox.warning(self, "Set Target Depth", "Enter a numeric depth in mm.")
            return
        if not math.isfinite(value) or value <= 0:
            QMessageBox.warning(
                self,
                "Set Target Depth",
                "Enter a numeric depth greater than 0 mm.",
            )
            return
        if value > self.drill_depth.maximum():
            QMessageBox.warning(
                self,
                "Set Target Depth",
                f"The target cannot exceed the supported maximum of {self.drill_depth.maximum():.3f} mm.",
            )
            return

        adjust_max_depth = value > max_depth
        if adjust_max_depth:
            answer = QMessageBox.question(
                self,
                "Increase Maximum Depth?",
                f"The target depth ({value:.3f} mm) is greater than Max Depth ({max_depth:.3f} mm). "
                f"Would you like to set Max Depth to {value:.3f} mm? Progress is retained only if all active holes have reached the current target depth.",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if answer != QMessageBox.Yes:
                return

        running = self.drill_thread is not None and self.drill_thread.is_alive()
        was_paused = self.drilling_paused
        completed_at_current_target = (
            not running and self._all_active_drilling_points_reached_target()
        )
        target_changed = value != self.current_target_depth_mm
        if not target_changed and not adjust_max_depth:
            return
        if target_changed and (running or was_paused) and not completed_at_current_target:
            answer = QMessageBox.warning(
                self,
                "Target Changed",
                "The target depth changed. Restart the round from the first eligible, unfrozen point?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if answer != QMessageBox.Yes:
                return

        if running and adjust_max_depth:
            self.pending_max_depth_adjustment = value
            self.restart_drill_round_after_pause = True
            self.pause_drilling_round()
            self.set_status("Pausing safely before increasing Max Depth and restarting.")
            return

        if adjust_max_depth:
            preserve_completed_progress = (
                not running and completed_at_current_target
            )
            self._preserve_drilling_progress_on_max_depth_change = preserve_completed_progress
            try:
                self.drill_depth.setValue(value)
            finally:
                self._preserve_drilling_progress_on_max_depth_change = False
        self.current_target_depth_mm = value
        self.update_current_target_depth_label()
        self.redraw_views()
        if adjust_max_depth and preserve_completed_progress:
            self.drilling_paused = True
            self.start_round_btn.setText("Continue")
        if running:
            self.restart_drill_round_after_pause = True
            self.pause_drilling_round()
            self.set_status(f"Target updated to {value:.3f} mm. Pausing before round restart.")
        elif was_paused and completed_at_current_target:
            self.drilling_paused = True
            self.start_round_btn.setText("Continue")
            self.set_status(f"Target updated to {value:.3f} mm. Continue when ready.")
        elif was_paused:
            self.drilling_paused = False
            self.start_round_btn.setText("Start")
            self.set_status(f"Restarting round to {value:.3f} mm.")
            QTimer.singleShot(150, self.start_drilling_round)

    def restart_drilling_round(self) -> None:
        running = self.drill_thread is not None and self.drill_thread.is_alive()
        if not running and not self.drilling_paused:
            QMessageBox.information(self, "Restart Round", "There is no active or paused round to restart.")
            return
        answer = QMessageBox.question(
            self,
            "Restart Drilling Round",
            "Restart from the first eligible, unfrozen point at the current target depth?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        if running:
            self.restart_drill_round_after_pause = True
            self.pause_drilling_round()
            self.set_status("Pausing safely before restarting the round.")
        else:
            self.drilling_paused = False
            self.start_round_btn.setText("Start")
            QTimer.singleShot(150, self.start_drilling_round)

    def update_seed_selector_label(self) -> None:
        if self.current_seed_index is None or not self.seeds:
            self.current_seed_coords.setText("Seed: -")
            return
        seed = self.seeds[self.current_seed_index]
        state = "surface set" if seed.dv is not None else "surface pending"
        self.current_seed_coords.setText(
            f"Seed {seed.index + 1} [{seed.ap:.2f}, {seed.ml:.2f}] {state}"
        )

    def on_seed_spin_changed(self, value: int) -> None:
        if not self.seeds:
            self.current_seed_index = None
            self.selected_craniotomy_point_index = None
            self.update_seed_selector_label()
            self.redraw_views()
            return
        self.current_seed_index = max(0, min(len(self.seeds) - 1, value - 1))
        self.selected_craniotomy_point_index = self.current_seed_index
        if hasattr(self, "craniotomy_points_list"):
            self.craniotomy_points_list.blockSignals(True)
            self.craniotomy_points_list.setCurrentRow(self.current_seed_index)
            self.craniotomy_points_list.blockSignals(False)
        self.update_seed_selector_label()
        self.redraw_views()

    def move_to_current_seed(self) -> None:
        if self.current_seed_index is None or not self.seeds:
            QMessageBox.information(self, "Craniotomy", "Generate seed points first.")
            return
        try:
            self._require_project_coordinates("craniotomy")
            seed = self.seeds[self.current_seed_index]
            seed_dv = self._craniotomy_center_surface_dv() - 0.5
            if not self._move_to_axis_position_with_progress(
                self._bregma_to_axis((seed.ap, seed.ml, seed_dv)),
                delay_seconds=1.0,
                title=f"Moving to Seed {seed.index + 1}",
                message="Moving to the seed position. Waiting for StereoDrive to report arrival…",
            ):
                return
            self.set_status(
                f"Moved to seed {seed.index + 1} target [{seed.ap:.2f}, {seed.ml:.2f}, {seed_dv:.2f}]. Search for the skull surface, then use 'Set Seed Surfaces'."
            )
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))

    def capture_surface(self) -> None:
        if not self._require_idle("Capture Surface"):
            return
        if self.current_seed_index is None or not self.seeds:
            QMessageBox.information(self, "Craniotomy", "Generate seed points first.")
            return
        try:
            self._require_project_coordinates("craniotomy")
            if QApplication.keyboardModifiers() & Qt.KeyboardModifier.ControlModifier:
                for seed in self.seeds:
                    seed.dv = 0.0
                    seed.sampled_ap = seed.ap
                    seed.sampled_ml = seed.ml
                self.current_seed_index = None
                self.compute_trajectory()
                self.update_seed_selector_label()
                self.redraw_views()
                self.set_status("Debug: set all seed surfaces to DV 0.00 and updated the trajectory.")
                return
            # Route the setup-panel button through the same safe positioning
            # and adjustment modal as the seed-list Set Surface button.
            self.selected_craniotomy_point_index = self.current_seed_index
            self.set_selected_craniotomy_surface()
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))

    def clear_surface_measurements(self) -> None:
        if not self._require_idle("Clear Surfaces"):
            return
        for seed in self.seeds:
            seed.dv = None
            seed.sampled_ap = None
            seed.sampled_ml = None
        self.trajectory = []
        self.craniotomy_surface_validated = []
        self.selected_craniotomy_point_index = None
        self.drilled_depths = []
        self.frozen_points = []
        self.borehole_signature = []
        self.borehole_depths = []
        self.frozen_boreholes = []
        self.drill_completed_points = 0
        self.drill_round_started_at = None
        self.drill_round_target_seconds = 0.0
        self.active_surface_dv = None
        self.active_depth_ratio = None
        self.active_drill_depth_mm = None
        self.current_target_depth_mm = self._initial_target_depth()
        self.drilling_paused = False
        self.start_round_btn.setText("Start")
        if self.freeze_draw_btn.isChecked():
            self.freeze_draw_btn.setChecked(False)
        if self.unfreeze_draw_btn.isChecked():
            self.unfreeze_draw_btn.setChecked(False)
        self.current_seed_index = 0 if self.seeds else None
        if self.seeds:
            self.current_seed_spin.blockSignals(True)
            self.current_seed_spin.setValue(1)
            self.current_seed_spin.blockSignals(False)
        self.update_seed_selector_label()
        self.refresh_craniotomy_points_list()
        self.update_current_target_depth_label()
        self.redraw_views()
        self.set_status("Cleared all captured surface measurements.")

    def clear_craniotomy(self) -> None:
        """Discard the active craniotomy plan without changing injection or calibration data."""
        if not self._require_idle("Clear Craniotomy"):
            return
        if not self.seeds and not self.trajectory:
            self.set_status("There is no active craniotomy to clear.")
            return
        response = QMessageBox.warning(
            self,
            "Clear Craniotomy?",
            "This removes the current craniotomy seeds, surface measurements, trajectory, drill progress, and frozen points. "
            "It does not change injection sites, Bregma/anchor calibration, or the craniotomy setup values.",
            QMessageBox.Yes | QMessageBox.Cancel,
            QMessageBox.Cancel,
        )
        if response != QMessageBox.Yes:
            return
        self.seeds.clear()
        self.craniotomy_coordinate_system = "bregma"
        self.trajectory.clear()
        self.borehole_signature = []
        self.borehole_depths = []
        self.frozen_boreholes = []
        self.craniotomy_surface_validated.clear()
        self.selected_craniotomy_point_index = None
        self.drilled_depths.clear()
        self.frozen_points.clear()
        self.current_seed_index = None
        self.current_seed_spin.blockSignals(True)
        self.current_seed_spin.setRange(1, 1)
        self.current_seed_spin.setValue(1)
        self.current_seed_spin.blockSignals(False)
        self.drill_completed_points = 0
        self.drill_round_started_at = None
        self.drill_round_target_seconds = 0.0
        self.active_surface_dv = None
        self.active_depth_ratio = None
        self.active_drill_depth_mm = None
        self.current_target_depth_mm = self._initial_target_depth()
        self.drilling_paused = False
        self.drill_pause_requested.clear()
        self.drill_stop_requested.clear()
        self.start_round_btn.setText("Start")
        if self.freeze_draw_btn.isChecked():
            self.freeze_draw_btn.setChecked(False)
        if self.unfreeze_draw_btn.isChecked():
            self.unfreeze_draw_btn.setChecked(False)
        self.update_seed_selector_label()
        self.refresh_craniotomy_points_list()
        self.update_current_target_depth_label()
        self.redraw_views()
        self.set_status("Cleared the current craniotomy.")

    def _discard_saved_session_data(self) -> None:
        """Discard surgery recovery data while preserving reusable preferences."""
        for path in (self._session_log_path(), self._project_session_path()):
            try:
                path.unlink(missing_ok=True)
            except OSError as exc:
                self.event_log.write("session.discard_failed", path=str(path), error=str(exc))
        self.bregma_axis = None
        self.bregma_yaw_deg = 0.0
        self.lambda_axis = None
        self.lambda_bregma = None
        self.anchor_axis = None
        self.anchor_bregma = None
        self.anchor2_axis = None
        self.anchor2_bregma = None
        self.anchor_reference_axis = None
        self.anchor2_reference_axis = None
        self.craniotomy_center_dv = None
        self.animal_number = None
        self.injection_export_records = []
        self._session_log_dirty = False
        self._save_general_settings()
        self.event_log.write("session.discarded")

    def clear_project(self) -> None:
        """Discard all recoverable project state while keeping application preferences."""
        if self._motion_is_active():
            QMessageBox.warning(self, "Clear Project", "Stop and finish the current operation before clearing the project.")
            return
        response = QMessageBox.warning(
            self,
            "Clear Project?",
            "This clears the current craniotomy, injection sites, Bregma/anchor calibration, and stored A/B/C locations. "
            "Keyboard shortcuts and reusable injection/craniotomy settings are kept.",
            QMessageBox.Yes | QMessageBox.Cancel,
            QMessageBox.Cancel,
        )
        if response != QMessageBox.Yes:
            return
        self.seeds.clear()
        self.trajectory.clear()
        self.borehole_signature = []
        self.borehole_depths = []
        self.frozen_boreholes = []
        self.drilled_depths.clear()
        self.frozen_points.clear()
        self.current_seed_index = None
        self.current_seed_spin.blockSignals(True)
        self.current_seed_spin.setRange(1, 1)
        self.current_seed_spin.setValue(1)
        self.current_seed_spin.blockSignals(False)
        self.drill_completed_points = 0
        self.drill_round_started_at = None
        self.drill_round_target_seconds = 0.0
        self.active_surface_dv = None
        self.active_depth_ratio = None
        self.active_drill_depth_mm = None
        self.current_target_depth_mm = self._initial_target_depth()
        self.drilling_paused = False
        self.drill_pause_requested.clear()
        self.drill_stop_requested.clear()
        self.start_round_btn.setText("Start")
        self.injection_sites.clear()
        if self.nudge_all_sites_active:
            self.nudge_all_sites_btn.setChecked(False)
        self.bregma_axis = None
        self.add_sites_on_map_checkbox.setChecked(False)
        self.anchor_axis = None
        self.anchor_bregma = None
        self.anchor2_axis = None
        self.anchor2_bregma = None
        self.coordinate_mode = "axis"
        self.craniotomy_coordinate_system = "bregma"
        self.injection_sites_coordinate_system = "bregma"
        self.quick_locations.clear()
        if self.freeze_draw_btn.isChecked():
            self.freeze_draw_btn.setChecked(False)
        if self.unfreeze_draw_btn.isChecked():
            self.unfreeze_draw_btn.setChecked(False)
        self.update_coordinate_mode_buttons()
        self.top_view.set_coordinate_mode_bregma(False)
        self.injection_sites_view.set_coordinate_mode_bregma(False)
        self.update_seed_selector_label()
        self.update_current_target_depth_label()
        self.refresh_injection_sites_list()
        self.redraw_views()
        try:
            self._project_session_path().unlink(missing_ok=True)
        except OSError:
            pass
        self._save_general_settings()
        self.set_status("Cleared the current project and its recovery session.")

    def compute_trajectory(self) -> None:
        if not self._require_idle("Compute Trajectory"):
            return
        self._invalidate_drilling_progress()
        captured = [seed for seed in self.seeds if seed.dv is not None]
        if len(captured) < 2:
            radius = self.diameter.value() / 2.0
            self.trajectory = self._flat_circle_trajectory(self.mid_ap.value(), self.mid_ml.value(), radius)
            self.craniotomy_surface_validated = [False] * len(self.trajectory)
            self.selected_craniotomy_point_index = 0 if self.seeds else None
            if len(self.drilled_depths) != len(self.trajectory):
                self.drilled_depths = [0.0] * len(self.trajectory)
            if len(self.frozen_points) != len(self.trajectory):
                self.frozen_points = [False] * len(self.trajectory)
            self._ensure_borehole_state(reset=True)
            self.redraw_views()
            self.refresh_craniotomy_points_list()
            return
        known = sorted(
            ((2.0 * math.pi * seed.index / len(self.seeds), seed.dv) for seed in self.seeds if seed.dv is not None),
            key=lambda item: item[0],
        )
        angles = [item[0] for item in known]
        values = [item[1] for item in known]
        radius = self.diameter.value() / 2.0
        self.trajectory = []
        for idx in range(self.trajectory_points.value() + 1):
            theta = 2.0 * math.pi * idx / self.trajectory_points.value()
            ap = self.mid_ap.value() + radius * math.cos(theta)
            ml = self.mid_ml.value() + radius * math.sin(theta)
            dv = self.interpolate_periodic(theta, angles, values) + self.cut_offset.value()
            self.trajectory.append((ap, ml, dv))
        self.drilled_depths = [0.0] * len(self.trajectory)
        self.frozen_points = [False] * len(self.trajectory)
        self.craniotomy_surface_validated = [False] * len(self.trajectory)
        self.selected_craniotomy_point_index = 0 if self.seeds else None
        self._ensure_borehole_state(reset=True)
        self.redraw_views()

    def _borehole_pattern(self, surfaces=None, frozen=None):
        surfaces = self.trajectory if surfaces is None else surfaces
        frozen = self.frozen_points if frozen is None else frozen
        if len(surfaces) < 4:
            return []
        if len(frozen) != len(surfaces):
            frozen = [False] * len(surfaces)
        pattern = pulsed_protocol.sample_boreholes(surfaces, self.hole_spacing_mm.value(), frozen)
        return pulsed_protocol.apply_borehole_freeze_overrides(pattern, self.frozen_boreholes)

    def _restore_borehole_progress(self, signature, depths, frozen_boreholes=()):
        """Restore hole depths only when the saved plan exactly matches this perimeter."""
        self.borehole_signature = []
        self.borehole_depths = []
        self.frozen_boreholes = []
        pattern = self._ensure_borehole_state(reset=True)
        try:
            saved_signature = [tuple(float(value) for value in point) for point in signature]
            saved_depths = [float(value) for value in depths]
            saved_frozen = list(frozen_boreholes)
            current_signature = [(ap, ml, dv) for ap, ml, dv, _frozen in pattern]
            if (len(saved_signature) == len(current_signature) == len(saved_depths)
                    and all(len(point) == 3 and all(math.isfinite(v) for v in point) for point in saved_signature)
                    and all(math.dist(saved, current) <= 1e-6
                            for saved, current in zip(saved_signature, current_signature, strict=True))
                    and all(math.isfinite(value) and 0 <= value <= 5.0 for value in saved_depths)
                    and len(saved_frozen) in (0, len(current_signature))
                    and all(value is None or isinstance(value, bool) for value in saved_frozen)):
                self.borehole_signature = current_signature
                self.borehole_depths = saved_depths
                self.frozen_boreholes = saved_frozen or [None] * len(current_signature)
        except (TypeError, ValueError):
            pass

    def _ensure_borehole_state(self, *, reset=False):
        try:
            pattern = self._borehole_pattern()
        except (TypeError, ValueError):
            pattern = []
        signature = [(float(ap), float(ml), float(dv)) for ap, ml, dv, _frozen in pattern]
        if reset or signature != self.borehole_signature or len(self.borehole_depths) != len(signature):
            self.borehole_signature = signature
            self.borehole_depths = [0.0] * len(signature)
            self.frozen_boreholes = [None] * len(signature)
        elif len(self.frozen_boreholes) != len(signature):
            self.frozen_boreholes = [None] * len(signature)
        return self._borehole_pattern()

    def _on_drilling_mode_changed(self, *_args) -> None:
        if not hasattr(self, "hole_spacing_mm"):
            return
        is_borehole = self.drilling_mode_combo.currentData() == "boreholes"
        self.hole_spacing_mm.setEnabled(is_borehole)
        self.trajectory_points.setEnabled(not is_borehole)
        self.round_time_label.setVisible(not is_borehole)
        self.round_time_seconds.setVisible(not is_borehole)
        if hasattr(self, "freeze_draw_btn"):
            self._update_freeze_mode_button_labels(is_borehole)
            self.clear_freeze_btn.setText("Clear Freezes")
            self.freeze_draw_btn.setToolTip(
                "Draw across individual burr-hole markers to freeze them."
                if is_borehole else "Draw along the perimeter to freeze sections."
            )
            self.unfreeze_draw_btn.setToolTip(
                "Draw across burr-hole markers to allow those holes to deepen again."
                if is_borehole else "Draw along frozen perimeter sections to unfreeze them."
            )
        if hasattr(self, "drilling_mode_description"):
            if is_borehole:
                self.drilling_mode_description.clear()
                self.drilling_mode_description.hide()
            else:
                self.drilling_mode_description.setText(
                    "Continuous path: traces the perimeter at each depth increment until Max Depth."
                )
                self.drilling_mode_description.show()
        if hasattr(self, "top_view"):
            self._invalidate_drilling_progress()
            self.redraw_views()
            self._autosave_project_session()
        self._update_round_status_labels()

    def _on_hole_spacing_changed(self, *_args) -> None:
        if not hasattr(self, "trajectory"):
            return
        self._invalidate_drilling_progress()
        if hasattr(self, "top_view"):
            self.redraw_views()
            self._autosave_project_session()
        self.refresh_craniotomy_points_list()

    def _on_drilling_geometry_changed(self, *_args) -> None:
        if not hasattr(self, "trajectory"):
            return
        self._invalidate_drilling_progress()
        if hasattr(self, "top_view"):
            self.redraw_views()
            self._autosave_project_session()

    def _invalidate_drilling_progress(self) -> None:
        """Reset tracked drilling progress and require a fresh Start after plan changes."""
        had_progress = (
            self.drilling_paused
            or any(depth > 0.0 for depth in self.drilled_depths)
            or any(depth > 0.0 for depth in self.borehole_depths)
            or self.drill_completed_points > 0
        )
        self.drill_completed_points = 0
        self.drilled_depths = [0.0] * len(self.trajectory)
        self.frozen_points = [False] * len(self.trajectory)
        self.borehole_signature = []
        self.borehole_depths = []
        self.frozen_boreholes = []
        self._ensure_borehole_state(reset=True)
        self.current_target_depth_mm = self._initial_target_depth()
        self.drilling_paused = False
        self.start_round_btn.setText("Start")
        if hasattr(self, "current_target_depth_label"):
            self.update_current_target_depth_label()
        if had_progress:
            self.drilling_progress_reset_requires_ack = True
            self.set_status("Plan changed; restart required.")

    def _all_active_drilling_points_reached_target(self) -> bool:
        """Return whether every non-frozen hole has verified the current target depth."""
        target = max(0.0, float(self.current_target_depth_mm))
        if target <= 0.0:
            return False
        if self.drilling_mode_combo.currentData() == "boreholes":
            pattern = self._ensure_borehole_state()
            depths = self.borehole_depths
            frozen = [hole[3] for hole in pattern]
        else:
            depths = self.drilled_depths
            frozen = self.frozen_points
        active_depths = [
            depth for depth, is_frozen in zip(depths, frozen, strict=False)
            if not is_frozen
        ]
        return (
            bool(depths)
            and any(depth > 0.0 for depth in depths)
            and all(depth + 0.0005 >= target for depth in active_depths)
        )

    def _on_max_drill_depth_changed(self, value: float) -> None:
        maximum = max(0.0, float(value))
        self._last_configured_max_depth_mm = maximum
        if not self._preserve_drilling_progress_on_max_depth_change:
            self._invalidate_drilling_progress()
        if hasattr(self, "top_view"):
            self.redraw_views()

    def _craniotomy_seed_count(self) -> int:
        return len(self.seeds)

    def refresh_craniotomy_points_list(self) -> None:
        if not hasattr(self, "craniotomy_points_list"):
            return
        count = self._craniotomy_seed_count()
        self.craniotomy_points_list.blockSignals(True)
        self.craniotomy_points_list.clear()
        for index in range(count):
            seed = self.seeds[index]
            state = f"surface DV {seed.dv:.2f} mm" if seed.dv is not None else "surface pending"
            item = QListWidgetItem(f"Seed {index + 1}: AP {seed.ap:.2f}, ML {seed.ml:.2f} — {state}")
            item.setForeground(QColor("#111827" if seed.dv is not None else "#9ca3af"))
            self.craniotomy_points_list.addItem(item)
        if count:
            selected = self.selected_craniotomy_point_index
            if selected is None or not 0 <= selected < count:
                selected = 0
                self.selected_craniotomy_point_index = selected
            self.craniotomy_points_list.setCurrentRow(selected)
        else:
            self.selected_craniotomy_point_index = None
        self.craniotomy_points_list.blockSignals(False)
        self.set_craniotomy_surface_btn.setEnabled(
            bool(self.seeds) and self.bregma_axis is not None and self.craniotomy_coordinate_system == "bregma"
        )
        if hasattr(self, "top_view"):
            self.redraw_views()

    def select_craniotomy_point(self, index: int) -> None:
        count = self._craniotomy_seed_count()
        if not 0 <= index < count:
            return
        self.selected_craniotomy_point_index = index
        self.current_seed_index = index
        self.current_seed_spin.blockSignals(True)
        self.current_seed_spin.setValue(index + 1)
        self.current_seed_spin.blockSignals(False)
        self.update_seed_selector_label()
        if self.craniotomy_points_list.currentRow() != index:
            self.craniotomy_points_list.setCurrentRow(index)
        self.redraw_views()

    def _set_borehole_controls_locked(self, locked: bool) -> None:
        """Disable craniotomy editing and movement controls during a drill round."""
        controls = list(self.craniotomy_setup_box.findChildren(QWidget))
        controls.extend((
            self.top_view, self.zoom_mode_combo,
            self.craniotomy_points_list, self.set_craniotomy_surface_btn,
        ))
        controls = list(dict.fromkeys(controls))
        if locked:
            if self._drilling_sequence_saved_enabled is not None:
                return
            self._drilling_sequence_saved_enabled = {
                control: control.isEnabled() for control in controls
            }
            for control in controls:
                if control is not self.start_round_btn:
                    control.setEnabled(False)
            # This button becomes Pause while the worker is active.
            self.start_round_btn.setEnabled(True)
            return

        if self._drilling_sequence_saved_enabled is None:
            return
        for control, was_enabled in self._drilling_sequence_saved_enabled.items():
            control.setEnabled(was_enabled)
        self._drilling_sequence_saved_enabled = None

    def _craniotomy_surface_dialog(self, index: int, ap: float, ml: float, plan_dv: float) -> str:
        dialog = QDialog(self)
        dialog.setWindowTitle("Set Craniotomy Seed Surface")
        dialog.setProperty("allow_motor_shortcuts", True)
        dialog.setProperty("craniotomy_surface_dialog", True)
        dialog.setProperty("allowed_motor_axes", "DV")
        dialog.setModal(True)
        layout = QVBoxLayout(dialog)
        layout.addWidget(QLabel("Move to surface"))
        drill_off_shortcut = QKeySequence(self.movement_key_bindings["drill_toggle"]).toString()
        layout.addWidget(QLabel(f"Press {drill_off_shortcut} to toggle drill power."))
        position_label = QLabel("Current Bregma position: reading…")
        layout.addWidget(position_label)
        button_row = QHBoxLayout()
        surface_button = QPushButton("Set and Move to Next")
        next_button = QPushButton("Move to Next")
        previous_button = QPushButton("Return to Previous Hole")
        cancel_button = QPushButton("Cancel")
        previous_button.setEnabled(index > 0)
        button_width = max(button.sizeHint().width() for button in (
            surface_button, next_button, previous_button, cancel_button
        ))
        for button in (surface_button, next_button, previous_button, cancel_button):
            button.setFixedWidth(button_width)
            button_row.addWidget(button, 1)
        surface_button.setDefault(True)
        layout.addLayout(button_row)
        result = {"action": "cancel"}

        position_timer = QTimer(dialog)

        def update_position() -> None:
            try:
                current_ap, current_ml, current_dv = self._axis_to_bregma(
                    self.controller.get_current_axis_position()
                )
                position_label.setText(
                    f"Current Bregma position: AP {current_ap:.2f}, "
                    f"ML {current_ml:.2f}, DV {current_dv:.2f} mm"
                )
            except Exception:
                # Position reads can briefly fail while a controller is
                # transitioning between movement commands; keep the modal open.
                pass

        def capture() -> None:
            if self.controller.has_active_motion():
                self.set_status("Wait for the current movement to finish before recording the craniotomy surface.")
                return
            result["action"] = "set"
            dialog.accept()

        def move_next() -> None:
            if self.controller.has_active_motion():
                self.set_status("Wait for the current movement to finish before moving to the next seed.")
                return
            result["action"] = "next"
            dialog.accept()

        def move_previous() -> None:
            if self.controller.has_active_motion():
                self.set_status("Wait for the current movement to finish before returning to the previous seed.")
                return
            result["action"] = "previous"
            dialog.accept()

        surface_button.clicked.connect(capture)
        next_button.clicked.connect(move_next)
        previous_button.clicked.connect(move_previous)
        cancel_button.clicked.connect(dialog.reject)
        self.validation_modal_active = True
        position_timer.timeout.connect(update_position)
        update_position()
        position_timer.start(150)
        try:
            dialog.exec()
        finally:
            position_timer.stop()
            self.validation_modal_active = False
            if self.controller.has_active_motion():
                self.stop_motion()
                self.controller.wait_until_stopped()
        return str(result["action"])

    def _confirm_start_drilling_after_surfaces(self) -> bool:
        prompt = QMessageBox(self)
        prompt.setWindowTitle("Seed Surfaces Complete")
        prompt.setText(
            "All seed surfaces are set. Would you like to start drilling or close this workflow?"
        )
        start_button = prompt.addButton("Start Drilling", QMessageBox.AcceptRole)
        close_button = prompt.addButton("Close Workflow", QMessageBox.RejectRole)
        prompt.setDefaultButton(start_button)
        prompt.exec()
        return prompt.clickedButton() is start_button

    def _finish_craniotomy_surface_workflow(self) -> None:
        self.set_status("Seed-surface workflow complete.")
        if not self.seeds or not all(seed.dv is not None for seed in self.seeds):
            return
        if not self._move_above_craniotomy_center():
            return
        if self._confirm_start_drilling_after_surfaces():
            self.start_drilling_round()

    def _prompt_drill_state_for_surface_workflow(self) -> bool:
        try:
            drill_is_on = bool(self.controller.reported_drill_state())
        except Exception as exc:
            QMessageBox.warning(
                self, "Drill State Unavailable",
                f"Could not check the drill state, so surface setting will not start.\n\n{exc}",
            )
            return False
        choice = QMessageBox.question(
            self,
            "Drill During Surface Setting",
            "Would you like the drill on while setting the craniotomy seed surfaces?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        desired_state = choice == QMessageBox.Yes
        if desired_state == drill_is_on:
            self.set_status("Drill on for surfaces." if desired_state else "Drill off for surfaces.")
            return True
        try:
            self.controller.set_drill_power(desired_state)
        except Exception as exc:
            QMessageBox.warning(
                self, "Drill Power Not Confirmed",
                f"Could not confirm the drill {'ON' if desired_state else 'OFF'}. Surface setting will not start.\n\n{exc}",
            )
            return False
        self.set_status("Drill on for surfaces." if desired_state else "Drill off for surfaces.")
        return True

    def _move_above_craniotomy_center(self) -> bool:
        """Return to the centre at the configured safe clearance before drilling."""
        clearance = (
            self.validation_clearance_mm
            if getattr(self.controller, "pulsed_protocol", False)
            else 2.0
        )
        center_dv = self._craniotomy_center_surface_dv() - clearance
        target_axis = self._bregma_to_axis((
            self.mid_ap.value(),
            self.mid_ml.value(),
            center_dv,
        ))
        path = self._axis_clearance_path(target_axis, target_axis[2])
        self.event_log.write(
            "drilling.return_above_centre_requested",
            centre_bregma=(self.mid_ap.value(), self.mid_ml.value(), center_dv),
            target_axis=target_axis,
            clearance_mm=clearance,
        )
        completed = self._move_through_axis_positions_with_progress(
            path,
            title="Moving Above Craniotomy Centre",
            message="Returning to a safe position above the craniotomy centre before drilling.",
        )
        self.event_log.write(
            "drilling.return_above_centre_finished" if completed else "drilling.return_above_centre_cancelled",
            target_axis=target_axis,
        )
        return completed

    def set_selected_craniotomy_surface(self) -> None:
        if not self._require_idle("Set Craniotomy Surface"):
            return
        if not self.seeds:
            QMessageBox.information(self, "Craniotomy Surface", "Generate craniotomy seed points first.")
            return
        if self.bregma_axis is None:
            QMessageBox.information(self, "Craniotomy Surface", "Set GUI Bregma before recording craniotomy surfaces.")
            return
        index = self.selected_craniotomy_point_index
        count = self._craniotomy_seed_count()
        if index is None or not 0 <= index < count:
            QMessageBox.information(self, "Craniotomy Surface", "Select a craniotomy seed in the list or on the map first.")
            return
        try:
            self._require_project_coordinates("craniotomy")
            if all(seed.dv is not None for seed in self.seeds):
                self._finish_craniotomy_surface_workflow()
                return
            if not self._prompt_drill_state_for_surface_workflow():
                return
            seed_index = index
            while seed_index < len(self.seeds):
                seed = self.seeds[seed_index]
                ap, ml = seed.ap, seed.ml
                plan_dv = seed.dv - self.validation_clearance_mm if seed.dv is not None else -1.0
                above_axis = self._bregma_to_axis((ap, ml, plan_dv))
                safe_path = self._axis_clearance_path(above_axis, above_axis[2])
                if not self._move_through_axis_positions_with_progress(
                    safe_path,
                    title="Moving Above Craniotomy Seed",
                    message=(f"Moving above seed {seed_index + 1} to DV {plan_dv:.2f} mm."
                             if seed.dv is not None else f"Moving to seed {seed_index + 1} at Bregma DV -1.00 mm."),
                ):
                    return
                action = self._craniotomy_surface_dialog(seed_index, ap, ml, plan_dv)
                if action == "cancel":
                    self.set_status(f"Seed-surface workflow cancelled at seed {seed_index + 1}.")
                    return
                self.current_seed_index = seed_index
                self.selected_craniotomy_point_index = seed_index
                if action == "set":
                    actual_ap, actual_ml, actual_dv = self._axis_to_bregma(self.controller.get_current_axis_position())
                    seed.dv = actual_dv
                    seed.sampled_ap = actual_ap
                    seed.sampled_ml = actual_ml
                    self.compute_trajectory()
                    self._autosave_project_session()
                    self.set_status(f"Recorded surface at seed {seed_index + 1}; moving to the next seed.")
                    seed_index += 1
                elif action == "previous":
                    seed_index = max(0, seed_index - 1)
                    self.current_seed_index = seed_index
                    self.selected_craniotomy_point_index = seed_index
                    self.set_status(f"Returning to seed {seed_index + 1} to set its surface.")
                else:
                    self.set_status(f"Skipped seed {seed_index + 1} without changing its surface.")
                    seed_index += 1
                self.refresh_craniotomy_points_list()
            self._finish_craniotomy_surface_workflow()
        except Exception as exc:
            QMessageBox.critical(self, "Craniotomy Surface", str(exc))

    def toggle_freeze_mode(self, enabled: bool) -> None:
        if enabled:
            self.unfreeze_draw_btn.blockSignals(True)
            self.unfreeze_draw_btn.setChecked(False)
            self.unfreeze_draw_btn.blockSignals(False)
        self.top_view.set_freeze_mode(enabled)
        self._set_craniotomy_edit_mode("freeze" if enabled else ("unfreeze" if self.unfreeze_draw_btn.isChecked() else None))
        if enabled:
            self.set_status("Freeze mode enabled.")
        elif self.trajectory:
            self.set_status("Freeze mode disabled.")

    def toggle_unfreeze_mode(self, enabled: bool) -> None:
        if enabled:
            self.freeze_draw_btn.blockSignals(True)
            self.freeze_draw_btn.setChecked(False)
            self.freeze_draw_btn.blockSignals(False)
        self.top_view.set_unfreeze_mode(enabled)
        self._set_craniotomy_edit_mode("unfreeze" if enabled else ("freeze" if self.freeze_draw_btn.isChecked() else None))
        if enabled:
            self.set_status("Unfreeze mode enabled.")
        elif self.trajectory:
            self.set_status("Unfreeze mode disabled.")

    def _freeze_mode_controls(self) -> tuple[QWidget, ...]:
        controls = list(self.craniotomy_setup_box.findChildren(QWidget))
        controls.extend((
            self.mid_ap, self.mid_ml, self.diameter, self.seed_count,
            self.trajectory_points, self.cut_offset, self.drill_depth,
            self.depth_per_round, self.skull_thickness_mm, self.round_time_seconds,
            self.drill_rate_mm_per_s, self.drilling_mode_combo, self.hole_spacing_mm,
            self.delay_at_depth,
            self.auto_start_rounds, self.current_seed_spin, self.craniotomy_load_btn,
            self.craniotomy_save_btn, self.set_center_btn, self.generate_seeds_btn,
            self.clear_surfaces_btn, self.clear_craniotomy_btn, self.move_seed_btn,
            self.capture_surface_btn, self.start_round_btn, self.change_target_depth_btn,
            self.craniotomy_points_list, self.set_craniotomy_surface_btn,
        ))
        return tuple(dict.fromkeys(controls))

    def _update_freeze_mode_button_labels(self, is_borehole: bool | None = None) -> None:
        if is_borehole is None:
            is_borehole = self.drilling_mode_combo.currentData() == "boreholes"
        freeze_label = "Freeze Burr Holes" if is_borehole else "Draw Freeze"
        unfreeze_label = "Unfreeze Burr Holes" if is_borehole else "Draw Unfreeze"
        self.freeze_draw_btn.setText("Inactivate freeze mode" if self.freeze_draw_btn.isChecked() else freeze_label)
        self.unfreeze_draw_btn.setText("Inactivate unfreeze mode" if self.unfreeze_draw_btn.isChecked() else unfreeze_label)

    def _set_craniotomy_edit_mode(self, mode: str | None) -> None:
        controls = self._freeze_mode_controls()
        if mode is None:
            if self._freeze_mode_saved_enabled is not None:
                for control, was_enabled in self._freeze_mode_saved_enabled.items():
                    control.setEnabled(was_enabled)
            self._freeze_mode_saved_enabled = None
        else:
            if self._freeze_mode_saved_enabled is None:
                self._freeze_mode_saved_enabled = {control: control.isEnabled() for control in controls}
            for control in controls:
                control.setEnabled(False)
            for control in (self.freeze_draw_btn, self.unfreeze_draw_btn, self.clear_freeze_btn):
                control.setEnabled(True)
        self.top_view.mode_label = {"freeze": "Freeze mode on", "unfreeze": "Unfreeze mode on"}.get(mode or "", "")
        self._update_freeze_mode_button_labels()
        self.top_view.update()

    def clear_frozen_points(self) -> None:
        if not self.frozen_points and not self.frozen_boreholes:
            return
        self.frozen_points = [False] * len(self.frozen_points)
        self.frozen_boreholes = [None] * len(self.frozen_boreholes)
        self.redraw_views()
        self.set_status("Cleared frozen perimeter points and burr holes.")

    def mark_frozen_point(self, index: int) -> None:
        if self.drilling_mode_combo.currentData() == "boreholes":
            pattern = self._ensure_borehole_state()
            if 0 <= index < len(pattern) and self.frozen_boreholes[index] is not True:
                self.frozen_boreholes[index] = True
                self.event_log.write("drilling.burr_hole_frozen", index=index, coordinates=pattern[index][:3])
                self.redraw_views()
                self._autosave_project_session()
            return
        if not self.trajectory or index < 0 or index >= len(self.trajectory):
            return
        if not self.frozen_points:
            self.frozen_points = [False] * len(self.trajectory)
        if not self.frozen_points[index]:
            self.frozen_points[index] = True
            self.event_log.write("drilling.trajectory_point_frozen", index=index,
                                 coordinates=self.trajectory[index])
            self.redraw_views()

    def unmark_frozen_point(self, index: int) -> None:
        if self.drilling_mode_combo.currentData() == "boreholes":
            pattern = self._ensure_borehole_state()
            if 0 <= index < len(pattern) and self.frozen_boreholes[index] is not False:
                self.frozen_boreholes[index] = False
                self.event_log.write("drilling.burr_hole_unfrozen", index=index, coordinates=pattern[index][:3])
                self.redraw_views()
                self._autosave_project_session()
            return
        if not self.frozen_points or index < 0 or index >= len(self.frozen_points):
            return
        if self.frozen_points[index]:
            self.frozen_points[index] = False
            self.event_log.write("drilling.trajectory_point_unfrozen", index=index,
                                 coordinates=self.trajectory[index])
            self.redraw_views()

    def interpolate_periodic(self, theta: float, angles: list[float], values: list[float]) -> float:
        theta = theta % (2.0 * math.pi)
        extended_angles = angles + [angles[0] + 2.0 * math.pi]
        extended_values = values + [values[0]]
        for idx in range(len(extended_angles) - 1):
            a0 = extended_angles[idx]
            a1 = extended_angles[idx + 1]
            if a0 <= theta <= a1:
                t = 0.0 if math.isclose(a0, a1) else (theta - a0) / (a1 - a0)
                return extended_values[idx] + t * (extended_values[idx + 1] - extended_values[idx])
        return values[-1]

    def start_pause_single_hole(self) -> None:
        if self._auto_stop_recovery_pending or self._drill_auto_stop_pending or self._single_hole_auto_stop.is_set():
            return
        if self.single_hole_thread is not None and self.single_hole_thread.is_alive():
            self.single_hole_pause_requested.set()
            self.single_hole_start_btn.setText("Pausing...")
            self.single_hole_start_btn.setEnabled(False)
            self.single_hole_status_signal.emit("Pausing after the current verified movement step.")
            # Interrupt a long controller move so the worker can reconcile the
            # actual position and perform the safe retract instead of waiting
            # indefinitely for goto_axis_position() to return.
            threading.Thread(target=self._stop_single_hole_for_pause, daemon=True).start()
            return

        if not self.single_hole_paused and not self._require_idle("Single Hole Drilling"):
            return
        if not getattr(self.controller, "supports_drilling_protocol", False):
            QMessageBox.warning(
                self,
                "Single Hole Drilling",
                "Connect with verified calibration and enable pulsed drilling in USB setup first.",
            )
            return

        try:
            target_depth = float(self.single_hole_depth_mm.value())
            depth_rate = float(self.single_hole_rate_mm_per_s.value())
            clearance = float(self.single_hole_clearance_mm.value())
            delay_at_depth = float(self.single_hole_delay_at_depth.value())
            if target_depth <= 0 or depth_rate <= 0 or clearance <= 0 or delay_at_depth < 0:
                raise StereoDriveError("Depth, drill rate, and retract clearance must be greater than zero; delay cannot be negative.")

            if self.single_hole_paused:
                origin = self.single_hole_origin_axis
                resting_axis = self._single_hole_hold_axis or self.single_hole_safe_retract_axis
                if origin is None or resting_axis is None:
                    raise StereoDriveError("Saved hole position is missing; cancel and verify the tool position.")
                current = tuple(self.controller.get_current_axis_position())
                if any(abs(a - b) > 0.01 for a, b in zip(current, resting_axis)):
                    raise StereoDriveError("Tool is no longer at the verified resting position. Verify position before resuming.")
                start_depth = self.single_hole_current_depth_mm
            else:
                origin = tuple(self.controller.get_current_axis_position())
                current = origin
                start_depth = 0.0

            if target_depth <= start_depth + 0.0005 and not (
                self.single_hole_paused and target_depth >= start_depth - 0.0005
            ):
                raise StereoDriveError("Target depth must be greater than the already drilled depth.")
            safe_retract = (origin[0], origin[1], origin[2] - clearance)
            plan = pulsed_protocol.single_hole_drilling_plan(
                current,
                origin,
                start_depth,
                target_depth,
                depth_rate,
            )
            target_position = (origin[0], origin[1], origin[2] + target_depth)
            retract_path = pulsed_protocol.line(target_position, safe_retract, 0.005)
            self.controller.validate_axis_path(
                [event.target for event in plan if event.target is not None] + retract_path
            )
            if not self._ensure_drill_on_for_drilling():
                return
            self.controller.prepare_motion()
        except Exception as exc:
            QMessageBox.warning(self, "Single Hole Drilling", str(exc))
            return

        self.single_hole_origin_axis = tuple(origin)
        self._single_hole_hold_axis = None
        self.single_hole_safe_retract_axis = tuple(safe_retract)
        self.single_hole_pause_requested.clear()
        self.single_hole_cancel_requested.clear()
        self._single_hole_target_update_pending = False
        self.single_hole_paused = False
        self.single_hole_start_btn.setText("Pause")
        self.single_hole_cancel_btn.setEnabled(True)
        self._set_single_hole_controls_locked(True)
        self.single_hole_origin_label.setText(
            f"Start position (Axis): AP {origin[0]:.3f}, ML {origin[1]:.3f}, DV {origin[2]:.3f} mm"
        )
        self.single_hole_depth_label.setText(f"Depth: {start_depth:.2f} mm of {target_depth:.2f} mm")
        self.single_hole_progress.setValue(int(1000 * min(1.0, start_depth / target_depth)))
        self.single_hole_status_signal.emit("Drilling from the captured start position.")
        self.status_signal.emit("Single-hole drilling started.")
        self.single_hole_thread = threading.Thread(
            target=self._run_single_hole_drilling,
            args=(plan, tuple(origin), target_depth, depth_rate, clearance, delay_at_depth),
            daemon=True,
        )
        self.single_hole_thread.start()

    def update_single_hole_target(self) -> None:
        """Apply the depth field as a new target during a running hole."""
        if self.single_hole_thread is None or not self.single_hole_thread.is_alive():
            self.set_status("Start a single-hole drill before updating its target.")
            return
        target = float(self.single_hole_depth_mm.value())
        if target <= self.single_hole_current_depth_mm + 0.0005:
            QMessageBox.warning(self, "Update target", "New target depth must be deeper than the verified current depth.")
            return
        self._single_hole_target_update_pending = True
        self.single_hole_status_signal.emit(
            f"Target updated to {target:.3f} mm; continuing from the current depth."
        )

    def _stop_single_hole_for_pause(self) -> None:
        try:
            self.controller.stop()
        except Exception as exc:
            self.status_signal.emit(f"Pause stop request failed: {exc}")

    def _set_single_hole_controls_locked(self, locked: bool) -> None:
        for control in (
            self.single_hole_rate_mm_per_s,
            self.single_hole_clearance_mm,
            self.single_hole_delay_at_depth,
        ):
            control.setEnabled(not locked)
        self.single_hole_depth_mm.setEnabled(True)
        self.single_hole_update_target_btn.setEnabled(locked)
        self.single_hole_start_btn.setEnabled(not self.single_hole_pause_requested.is_set())
        self.single_hole_cancel_btn.setEnabled(locked or self.single_hole_paused)

    def _run_single_hole_drilling(self, plan, origin, target_depth, depth_rate, clearance,
                                  delay_at_depth: float = 3.0, *, _continuation: bool = False) -> None:
        outcome = "completed"
        detail = "Hole depth reached; drill is off and tool is retracted."
        try:
            def on_event(event):
                if event.target is None:
                    return
                actual = tuple(self.controller.get_current_axis_position())
                depth = max(0.0, min(target_depth, actual[2] - origin[2]))
                self.single_hole_current_depth_mm = depth
                self.single_hole_progress_signal.emit(depth)
                if event.phase == "single_hole_reentry":
                    self.single_hole_status_signal.emit(
                        f"Returned to saved depth {depth:.2f} mm; drilling deeper."
                    )
                    self.status_signal.emit(f"Returned to the saved hole depth {depth:.2f} mm.")
                else:
                    self.single_hole_status_signal.emit(f"Drilling at {depth:.2f} mm.")
                    self.status_signal.emit(f"Single hole drilling at {depth:.2f} mm.")

            pulsed_protocol.execute(
                self.controller,
                plan,
                stop_requested=self.single_hole_cancel_requested.is_set,
                pause_requested=self.single_hole_pause_requested.is_set,
                retract_on_pause=True,
                on_event=on_event,
                catch_up_phases={"single_hole_drill"},
            )
            if self._single_hole_target_update_pending:
                requested_depth = float(self.single_hole_depth_mm.value())
                if requested_depth > target_depth + 0.0005:
                    current = tuple(self.controller.get_current_axis_position())
                    current_depth = max(0.0, min(requested_depth, current[2] - origin[2]))
                    self._single_hole_target_update_pending = False
                    continuation = pulsed_protocol.single_hole_drilling_plan(
                        current, origin, current_depth, requested_depth, depth_rate
                    )
                    self._run_single_hole_drilling(
                        continuation, origin, requested_depth, depth_rate, clearance,
                        delay_at_depth, _continuation=True,
                    )
                    return
                self._single_hole_target_update_pending = False
            delay_deadline = time.monotonic() + delay_at_depth
            while time.monotonic() < delay_deadline:
                if self.single_hole_cancel_requested.is_set():
                    raise pulsed_protocol.PulseCancelled("Single-hole operation cancelled during depth delay.")
                if self.single_hole_pause_requested.is_set():
                    raise pulsed_protocol.PulsePaused("Single-hole operation paused during depth delay.")
                remaining = delay_deadline - time.monotonic()
                self.single_hole_status_signal.emit(f"Waiting at depth ({remaining:.1f}s remaining).")
                time.sleep(min(0.03, remaining))
            if self._single_hole_auto_stop.is_set():
                return
            self.single_hole_status_signal.emit("Turning drill off and verifying power state.")
            self.controller.turn_drill_off()
            if self._single_hole_auto_stop.is_set():
                return
            self.single_hole_status_signal.emit("Drill off; retracting to the safe clearance position.")
            self._retract_single_hole_to_clearance(origin, clearance, stop_first=False, fast=True)
        except pulsed_protocol.PulsePaused:
            if self._single_hole_auto_stop.is_set():
                return
            outcome = "paused"
            try:
                actual = tuple(self.controller.get_current_axis_position())
                depth = max(0.0, min(target_depth, actual[2] - origin[2]))
                self.single_hole_current_depth_mm = depth
                self.controller.prepare_motion()
                self.controller.turn_drill_off()
                self._retract_single_hole_to_clearance(origin, clearance, stop_first=False, fast=True)
                detail = "Paused; drill is off and tool is retracted. Resume returns to the saved depth."
            except Exception as exc:
                outcome = "error"
                detail = f"Pause retract failed: {exc}. Verify physical position before moving."
        except pulsed_protocol.PulseCancelled:
            if self._single_hole_auto_stop.is_set():
                return
            outcome = "cancelled"
            try:
                actual = tuple(self.controller.get_current_axis_position())
                depth = max(0.0, min(target_depth, actual[2] - origin[2]))
                self.single_hole_current_depth_mm = depth
                self._retract_single_hole_to_clearance(origin, clearance, stop_first=True)
                detail = "Cancelled; drill is off and tool is retracted. Verify position before another hole."
            except Exception as exc:
                outcome = "error"
                detail = f"Stop or retract could not be verified: {exc}. Use physical Stop and verify position."
        except Exception as exc:
            if self._single_hole_auto_stop.is_set():
                return
            if self.single_hole_pause_requested.is_set() and not self.single_hole_cancel_requested.is_set():
                outcome = "paused"
                try:
                    actual = tuple(self.controller.get_current_axis_position())
                    depth = max(0.0, min(target_depth, actual[2] - origin[2]))
                    self.single_hole_current_depth_mm = depth
                    self.controller.prepare_motion()
                    self.controller.turn_drill_off()
                    self._retract_single_hole_to_clearance(origin, clearance, stop_first=False, fast=True)
                    detail = "Paused; drill is off and tool is retracted. Resume returns to the saved depth."
                except Exception as pause_exc:
                    outcome = "error"
                    detail = f"Pause retract failed: {pause_exc}. Verify physical position before moving."
            else:
                outcome = "error"
                detail = f"Drilling stopped: {exc}. Verify physical position before restarting."
                try:
                    self.controller.stop()
                    self.controller.wait_until_stopped()
                except Exception:
                    pass
                try:
                    self.controller.turn_drill_off()
                except Exception:
                    pass
        finally:
            if not _continuation:
                if self._single_hole_auto_stop.is_set():
                    outcome = "auto_stop"
                    detail = "Auto-Stop triggered. Single-hole drilling paused."
                self.single_hole_finished_signal.emit(outcome, self.single_hole_current_depth_mm, detail)

    def _retract_single_hole_to_clearance(self, origin, clearance, *, stop_first: bool, fast: bool = False) -> None:
        if stop_first:
            self.controller.stop()
            self.controller.wait_until_stopped()
            # Stop motion first, then explicitly disable drill power before
            # any retract command is issued.
            self.controller.turn_drill_off()
            self.controller.prepare_motion()
        else:
            if bool(self.controller.reported_drill_state()):
                raise StereoDriveError("Drill power is still reported ON; retract was not started.")
            self.controller.prepare_motion()
        safe_dv = origin[2] - clearance
        # A completed hole can leave the tool in one full-speed clearance move;
        # interrupted operations retain the small verified-step retract.
        self.controller.move_axis_to_target(
            "DV", safe_dv, step_mm=clearance if fast else 0.005, dwell_seconds=0
        )
        self.controller.wait_until_stopped()
        actual = tuple(self.controller.get_current_axis_position())
        expected = (origin[0], origin[1], safe_dv)
        if any(abs(a - b) > 0.01 for a, b in zip(actual, expected)):
            raise StereoDriveError("Retract position did not match the verified target.")
        if bool(self.controller.reported_drill_state()):
            raise StereoDriveError("Drill power is still reported ON after retract.")
        self.single_hole_safe_retract_axis = expected

    def _update_single_hole_progress(self, depth: float) -> None:
        target = max(0.01, float(self.single_hole_depth_mm.value()))
        depth = max(0.0, min(target, depth))
        self.single_hole_depth_label.setText(f"Depth: {depth:.2f} mm of {target:.2f} mm")
        self.single_hole_progress.setValue(int(1000 * depth / target))

    def _set_single_hole_status(self, message: str) -> None:
        self.single_hole_status_label.setText(f"Status: {message}")

    def _on_single_hole_finished(self, outcome: str, depth: float, detail: str) -> None:
        if outcome == "auto_stop":
            self.single_hole_paused = True
            self.single_hole_start_btn.setEnabled(False)
            self.single_hole_cancel_btn.setEnabled(False)
            self._set_single_hole_status(detail)
            self.set_status("Auto-Stop triggered.")
            return
        if outcome == "paused":
            self.single_hole_paused = True
            self.single_hole_start_btn.setText("Resume")
            self.single_hole_start_btn.setEnabled(True)
            self.single_hole_cancel_btn.setEnabled(True)
            self._set_single_hole_status(detail)
            self.status_signal.emit("Single hole paused and retracted.")
            if self._single_hole_target_update_pending:
                self._single_hole_target_update_pending = False
                QTimer.singleShot(100, self.start_pause_single_hole)
            return
        self.single_hole_paused = False
        self.single_hole_pause_requested.clear()
        self.single_hole_cancel_requested.clear()
        self.single_hole_start_btn.setText("Start")
        self._set_single_hole_controls_locked(False)
        self._set_single_hole_status(detail)
        if outcome in ("completed", "auto_stop_retracted"):
            if outcome == "completed":
                self.single_hole_progress.setValue(1000)
                self.status_signal.emit("Single-hole drilling completed.")
            QTimer.singleShot(0, lambda completed_depth=depth: self._offer_single_hole_extension(completed_depth))
        elif outcome == "cancelled":
            self.status_signal.emit("Single-hole operation cancelled.")
        else:
            self.status_signal.emit("Single-hole stop requires position verification.")

    def _offer_single_hole_auto_stop_actions(self) -> None:
        if not self._single_hole_auto_stop.is_set():
            return
        if self.single_hole_thread is not None and self.single_hole_thread.is_alive():
            QTimer.singleShot(50, self._offer_single_hole_auto_stop_actions)
            return
        origin = self.single_hole_origin_axis
        try:
            if origin is None or self.controller.reported_drill_state():
                raise StereoDriveError("Could not verify the stopped hole and drill state.")
            current = tuple(self.controller.get_current_axis_position())
        except Exception as exc:
            self._set_single_hole_status(f"Auto-Stop triggered. Verify the stopped position: {exc}")
            return
        depth = max(0.0, current[2] - origin[2])
        self.single_hole_current_depth_mm = depth
        self._update_single_hole_progress(depth)
        self._single_hole_hold_axis = current
        self.single_hole_paused = True
        choice = QMessageBox(self)
        choice.setWindowTitle("Auto-Stop triggered")
        choice.setText("The drill and motion are stopped. Choose what to do with this hole.")
        disable = choice.addButton("Disable Auto-Stop", QMessageBox.ActionRole)
        retract = choice.addButton("Retract", QMessageBox.ActionRole)
        pause = choice.addButton("Pause", QMessageBox.RejectRole)
        choice.setDefaultButton(pause)
        choice.exec()
        self._single_hole_auto_stop.clear()
        self.single_hole_cancel_requested.clear()
        self.single_hole_pause_requested.clear()
        if choice.clickedButton() is retract:
            clearance = float(self.single_hole_clearance_mm.value())
            self.single_hole_paused = False
            self.single_hole_start_btn.setEnabled(False)
            self._set_single_hole_status("Retracting to clearance after Auto-Stop.")

            def retract_worker():
                try:
                    self._retract_single_hole_to_clearance(origin, clearance, stop_first=False, fast=True)
                except Exception as exc:
                    self.single_hole_finished_signal.emit("error", depth, f"Retract failed: {exc}")
                else:
                    self._single_hole_hold_axis = None
                    self.single_hole_finished_signal.emit("auto_stop_retracted", depth, "Drill off and retracted.")

            self.single_hole_thread = threading.Thread(target=retract_worker, daemon=True)
            self.single_hole_thread.start()
        else:
            self.single_hole_start_btn.setText("Resume")
            self._set_single_hole_controls_locked(True)
            self._set_single_hole_status("Paused at the stopped depth. The drill is off.")
            if choice.clickedButton() is disable:
                self._set_drill_auto_stop(self.controller.drive, 0, automatic=False)

    def _offer_single_hole_extension(self, completed_depth: float) -> None:
        """Offer a deeper pass from the verified, retracted hole position."""
        if self.single_hole_thread is not None and self.single_hole_thread.is_alive():
            QTimer.singleShot(100, lambda: self._offer_single_hole_extension(completed_depth))
            return
        choice = QMessageBox(self)
        choice.setWindowTitle("Hole depth reached")
        choice.setText(f"The hole has reached {completed_depth:.3f} mm and the tool is retracted.")
        choice.setInformativeText("Do you want to continue deeper?")
        deeper_button = choice.addButton("Go deeper", QMessageBox.AcceptRole)
        choice.addButton("Finish", QMessageBox.RejectRole)
        choice.setDefaultButton(deeper_button)
        choice.exec()
        if choice.clickedButton() is not deeper_button:
            return
        target, accepted = QInputDialog.getDouble(
            self,
            "Go Deeper?",
            "New hole depth (mm):",
            float(completed_depth),
            float(completed_depth + 0.005),
            5.0,
            3,
        )
        if not accepted or target <= completed_depth + 0.0005:
            return
        self.single_hole_current_depth_mm = completed_depth
        self.single_hole_paused = True
        self._set_single_hole_status(
            f"Extending hole from {completed_depth:.3f} mm to {target:.3f} mm."
        )
        self.single_hole_depth_mm.setValue(target)
        self.start_pause_single_hole()

    def cancel_single_hole(self, *, emergency: bool = False) -> None:
        if self.single_hole_thread is not None and self.single_hole_thread.is_alive():
            self.single_hole_cancel_requested.set()
            self.single_hole_start_btn.setEnabled(False)
            self.single_hole_cancel_btn.setEnabled(False)
            message = "Stopping after the current verified step, switching drill off, and retracting." if emergency else "Cancelling after the current verified step and retracting."
            self.single_hole_status_signal.emit(message)
            self.status_signal.emit("Stopping single-hole drilling.")
            return
        if self.single_hole_paused:
            held_in_place = self._single_hole_hold_axis is not None
            self._single_hole_hold_axis = None
            self._single_hole_auto_stop.clear()
            self.single_hole_paused = False
            self.single_hole_origin_axis = None
            self.single_hole_safe_retract_axis = None
            self.single_hole_current_depth_mm = 0.0
            self.single_hole_progress.setValue(0)
            self.single_hole_start_btn.setText("Start")
            self._set_single_hole_controls_locked(False)
            self._set_single_hole_status(
                "Paused hole cancelled; tool remains at the stopped position."
                if held_in_place else "Paused hole cancelled; tool remains retracted."
            )

    def stop_motion(self) -> None:
        self._auto_stop_restart_cancelled.set()
        self.event_log.write("movement.stop_requested", operation_active=self._motion_is_active())
        self.drill_stop_requested.set()
        if self.single_hole_thread is not None and self.single_hole_thread.is_alive():
            self.single_hole_cancel_requested.set()
        self.injection_stop_requested.set()
        if self.validation_move_cancel_callback is not None:
            self.validation_move_cancel_callback()
        try:
            self.controller.stop()
            self.set_status("Sent Stop command.")
        except Exception as exc:
            QMessageBox.critical(self, "StereoDrive", str(exc))
        finally:
            if self.injection_thread is not None and self.injection_thread.is_alive():
                try:
                    self.controller.stop_injectomate_motion()
                except Exception as exc:
                    self.set_status(f"Syringe stop could not be confirmed: {exc}")

    def emergency_stop_all(self) -> None:
        """Stop every active workflow and switch drill power off if possible."""
        self.event_log.write("emergency_stop.requested", operation_active=self._motion_is_active())
        self.stop_motion()
        try:
            self.controller.set_drill_power(False)
        except Exception as exc:
            self.event_log.write(
                "emergency_stop.drill_off_failed",
                error_type=type(exc).__name__,
                error=str(exc),
            )
        self.set_status("Emergency stop sent; all active work was cancelled.")

    def set_drill_completed_points(self, completed_points: int) -> None:
        self.drill_completed_points = completed_points
        self.redraw_views()

    def start_drilling_round(self) -> None:
        self.event_log.write(
            "drilling.round_requested",
            target_depth_mm=self.current_target_depth_mm,
            max_depth_mm=float(self.drill_depth.value()),
            mode=str(self.drilling_mode_combo.currentData()),
            drill_rate_mm_per_s=float(self.drill_rate_mm_per_s.value()),
        )
        if not getattr(self.controller,"supports_drilling_protocol",True):
            QMessageBox.warning(self,"Direct USB setup","Connect with calibrated USB first. Continuous-speed drilling is not implemented.")
            return
        if self.drill_thread is not None and self.drill_thread.is_alive():
            self.pause_drilling_round()
            return
        if not self._require_idle("Drilling"):
            return
        if self.drilling_progress_reset_requires_ack:
            answer = QMessageBox.warning(
                self,
                "Drilling Progress Reset",
                "The plan changed, so recorded drill progress was reset. Existing physical holes may still be present. Verify the site and surface before restarting to avoid drilling too deeply. Start anyway?",
                QMessageBox.Yes | QMessageBox.Cancel,
                QMessageBox.Cancel,
            )
            if answer != QMessageBox.Yes:
                return
            self.drilling_progress_reset_requires_ack = False
        try:
            self._require_project_coordinates("craniotomy")
        except Exception as exc:
            QMessageBox.warning(self, "Drilling", str(exc))
            return
        spaced_boreholes = self.drilling_mode_combo.currentData() == "boreholes"
        seed_surfaces_ready = len(self.seeds) >= 2 and all(seed.dv is not None for seed in self.seeds)
        perimeter_surfaces_ready = (
            bool(self.trajectory)
            and len(self.craniotomy_surface_validated) == len(self.trajectory)
            and all(self.craniotomy_surface_validated)
        )
        if self.seeds and not seed_surfaces_ready and not perimeter_surfaces_ready:
            answer = QMessageBox.question(
                self,
                "Seed Surfaces Required",
                "Craniotomy seed surfaces have not all been set. Would you like to enter the Set Seed Surfaces workflow now?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if answer == QMessageBox.Yes:
                first_unset_seed = next(
                    (index for index, seed in enumerate(self.seeds) if seed.dv is None),
                    0,
                )
                self.current_seed_index = first_unset_seed
                self.selected_craniotomy_point_index = first_unset_seed
                self.current_seed_spin.setValue(first_unset_seed + 1)
                self.set_selected_craniotomy_surface()
            return
        if spaced_boreholes and not seed_surfaces_ready:
            QMessageBox.information(
                self,
                "Craniotomy Seed Surfaces Required",
                "Generate craniotomy seed points first, then set their surfaces. The surface at each spaced burr hole is inferred from the interpolated seed-surface profile.",
            )
            return
        if not self.trajectory or not (seed_surfaces_ready or (not spaced_boreholes and perimeter_surfaces_ready)):
            QMessageBox.information(
                self,
                "Craniotomy",
                "Capture all seed surfaces, or manually set the surface for every perimeter point, before drilling.",
            )
            return
        max_depth = max(0.0, self.drill_depth.value())
        if self.current_target_depth_mm <= 0.0:
            self.current_target_depth_mm = self._initial_target_depth()
        depth = min(self.current_target_depth_mm, max_depth)
        self.current_target_depth_mm = depth
        self.update_current_target_depth_label()
        if depth <= 0.0:
            QMessageBox.information(self, "Craniotomy", "Current target depth must be greater than zero.")
            return
        if not self._ensure_drill_on_for_drilling():
            return
        try:self.controller.prepare_motion()
        except Exception as exc:
            QMessageBox.warning(self,"Drilling setup",str(exc));return
        if self.nudge_all_sites_active:
            self.nudge_all_sites_btn.setChecked(False)
        self.drill_pause_requested.clear()
        self.drill_stop_requested.clear()
        self.drilling_paused = False
        self.drill_completed_points = 0
        if spaced_boreholes and not getattr(self.controller, "pulsed_protocol", False):
            QMessageBox.warning(self, "Spaced Burr Holes", "Spaced burr-hole drilling requires the verified pulsed controller workflow.")
            return
        if spaced_boreholes:
            hole_pattern = self._ensure_borehole_state()
            current_depths = list(self.borehole_depths)
            frozen_points = [hole[3] for hole in hole_pattern]
        else:
            current_depths = list(self.drilled_depths or [0.0] * len(self.trajectory))
            frozen_points = list(self.frozen_points or [False] * len(self.trajectory))
        if not any((not frozen) and current_depth + 0.0005 < depth for current_depth, frozen in zip(current_depths, frozen_points, strict=False)):
            self.on_drill_round_finished("completed")
            return
        round_time_seconds = self.round_time_seconds.value()
        self.drill_round_started_at = time.monotonic()
        self.drill_round_target_seconds = 0.0 if spaced_boreholes else round_time_seconds
        self.active_drill_depth_mm = depth
        self.active_depth_ratio = 0.0
        self.start_round_btn.setText("Pause")
        surface_targets = [self._bregma_to_axis(point) for point in self.trajectory]
        self.pulsed_clearance_mm=self.validation_clearance_mm
        self.pulsed_drill_rate=float(self.drill_rate_mm_per_s.value()) if getattr(self.controller,"pulsed_protocol",False) else 1.0
        self.pulsed_drill_thickness_mm=max(float(self.skull_thickness_mm.value()), float(depth), 0.001)
        clearance=self.pulsed_clearance_mm if getattr(self.controller,"pulsed_protocol",False) else 2.0
        self.drill_clearance_axis_dv = self.bregma_axis[2] - (clearance if getattr(self.controller,"pulsed_protocol",False) else .5)
        target_depths = [
            current_depth if frozen else max(current_depth, depth)
            for current_depth, frozen in zip(current_depths, frozen_points, strict=False)
        ]
        if surface_targets:
            self.active_surface_dv = surface_targets[0][2]
        center_above_position = self._bregma_to_axis((
            self.mid_ap.value(),
            self.mid_ml.value(),
            self._craniotomy_center_surface_dv() - clearance,
        ))
        if getattr(self.controller,"pulsed_protocol",False):
            try:
                self._preflight_pulsed_drilling(surface_targets,current_depths,target_depths,frozen_points,round_time_seconds,center_above_position)
                if not self.controller.reported_drill_state():raise StereoDriveError("Drill power is reported OFF. Explicitly turn it on and verify the spindle before starting.")
            except Exception as exc:
                try:self.controller.turn_drill_off()
                except Exception:pass
                self.on_drill_round_finished("error")
                QMessageBox.warning(self,"Pulsed drilling preflight",str(exc));return
        self.drill_thread = threading.Thread(
            target=self._run_drilling_round,
            args=(
                surface_targets,
                current_depths,
                target_depths,
                frozen_points,
                round_time_seconds,
                depth,
                center_above_position,
            ),
            daemon=True,
        )
        self._set_borehole_controls_locked(True)
        self.event_log.write(
            "drilling.round_started",
            target_depth_mm=depth,
            mode=str(self.drilling_mode_combo.currentData()),
            settings=vars(self._craniotomy_config()),
            drill_rate_mm_per_s=self.pulsed_drill_rate,
            surface_targets_axis=surface_targets,
            current_depths_mm=current_depths,
            target_depths_mm=target_depths,
            frozen_points=frozen_points,
            centre_above_axis=center_above_position,
        )
        self.drill_thread.start()

    def pause_drilling_round(self) -> None:
        self.event_log.write("drilling.pause_requested")
        self.drill_pause_requested.set()
        self.set_status("Pausing at verified idle and retracting to configured clearance.")

    def on_drill_round_finished(self, outcome: str) -> None:
        self.event_log.write(
            "drilling.round_finished",
            outcome=outcome,
            target_depth_mm=self.current_target_depth_mm,
            progress_reset_ack_required=self.drilling_progress_reset_requires_ack,
        )
        self._set_borehole_controls_locked(False)
        self.drill_round_started_at = None
        self.drill_round_target_seconds = 0.0
        self.drill_completed_points = 0
        if outcome == "paused":
            self.drilling_paused = True
            self.start_round_btn.setText("Continue")
            if self.pending_max_depth_adjustment is not None:
                new_max_depth = self.pending_max_depth_adjustment
                self.pending_max_depth_adjustment = None
                self.drill_depth.setValue(new_max_depth)
                self.current_target_depth_mm = new_max_depth
                self.update_current_target_depth_label()
            self._autosave_project_session()
            self.redraw_views()
            if self.restart_drill_round_after_pause:
                self.restart_drill_round_after_pause = False
                self.drilling_paused = False
                self.start_round_btn.setText("Start")
                self.set_status(
                    f"Restarting round to {self.current_target_depth_mm:.3f} mm from the first eligible point."
                )
                QTimer.singleShot(150, self.start_drilling_round)
            return
        if outcome in ("stopped", "error"):
            self.restart_drill_round_after_pause = False
            self.pending_max_depth_adjustment = None
            self.drilling_paused = False
            self.start_round_btn.setText("Start")
            self.redraw_views()
            return
        if self.restart_drill_round_after_pause:
            self.restart_drill_round_after_pause = False
            self.drilling_paused = False
            self.start_round_btn.setText("Start")
            self.set_status(
                f"Restarting round to {self.current_target_depth_mm:.3f} mm from the first eligible point."
            )
            self.redraw_views()
            QTimer.singleShot(150, self.start_drilling_round)
            return
        max_depth = max(0.0, self.drill_depth.value())
        completed_depth = self.current_target_depth_mm
        if completed_depth >= max_depth - 0.0005:
            self.current_target_depth_mm = max_depth
            self.drilling_paused = True
            self.start_round_btn.setText("Continue")
            self.update_current_target_depth_label()
            try:
                self.controller.turn_drill_off()
                if self.controller.reported_drill_state() is True:
                    raise StereoDriveError("The controller still reports the drill as ON.")
            except Exception as exc:
                self.set_status("Drilling complete; drill shutoff needs attention.")
                QMessageBox.warning(
                    self,
                    "Drill Shutoff",
                    f"The drilling sequence is complete, but the drill could not be verified OFF: {exc}. Use the physical Stop if needed.",
                )
            else:
                self.set_status("Drilling complete; drill is off.")
            self.redraw_views()
            self._prompt_increase_drilling_depth_or_stop()
            return
        self.current_target_depth_mm = min(max_depth, completed_depth + self.depth_per_round.value())
        self.update_current_target_depth_label()
        if self.auto_start_rounds.isChecked():
            should_continue = self.show_next_round_countdown(self.current_target_depth_mm)
            if should_continue:
                self.drilling_paused = False
                self.start_round_btn.setText("Pause")
                self.set_status(f"Starting next drilling round to {self.current_target_depth_mm:.3f} mm.")
                QTimer.singleShot(100, self.start_drilling_round)
            else:
                self.drilling_paused = True
                self.start_round_btn.setText("Continue")
                self.set_status(f"Paused before next round to {self.current_target_depth_mm:.3f} mm.")
                if getattr(self.controller,"pulsed_protocol",False):
                    try:self.controller.turn_drill_off()
                    except Exception as exc:QMessageBox.warning(self,"Drill OFF",str(exc)+" Use physical Stop if needed.")
        else:
            self.drilling_paused = True
            self.start_round_btn.setText("Continue")
            self.set_status(f"Round complete. Next target depth is {self.current_target_depth_mm:.3f} mm.")
        self.redraw_views()

    def _prompt_increase_drilling_depth_or_stop(self) -> None:
        prompt = QMessageBox(self)
        prompt.setWindowTitle("Craniotomy Target Reached")
        prompt.setText(
            f"All active holes reached {self.current_target_depth_mm:.3f} mm. "
            "Would you like to increase the depth or stop?"
        )
        increase_button = prompt.addButton("Increase Depth", QMessageBox.AcceptRole)
        stop_button = prompt.addButton("Stop", QMessageBox.RejectRole)
        prompt.setDefaultButton(stop_button)
        prompt.setEscapeButton(stop_button)
        QApplication.beep()
        prompt.exec()
        if prompt.clickedButton() is increase_button:
            previous_target = self.current_target_depth_mm
            self.change_current_target_depth()
            if self.current_target_depth_mm > previous_target + 0.0005:
                self.drilling_paused = False
                self.set_status(
                    f"Continuing drilling to {self.current_target_depth_mm:.3f} mm."
                )
                QTimer.singleShot(150, self.start_drilling_round)
        else:
            self.set_status("Craniotomy stopped at the current target depth.")

    def _craniotomy_center_surface_dv(self) -> float:
        if self.craniotomy_center_dv is not None:
            return self.craniotomy_center_dv
        captured_dvs = [seed.dv for seed in self.seeds if seed.dv is not None]
        if captured_dvs:
            return (sum(captured_dvs) / len(captured_dvs)) + self.cut_offset.value()
        if self.active_surface_dv is not None:
            return self.active_surface_dv - self.bregma_axis[2]
        return 0.0

    def show_next_round_countdown(self, target_depth_mm: float) -> bool:
        duration_s = max(0.0, float(self.drill_round_wait_seconds.value()))
        if duration_s <= 0.0:
            return True
        QApplication.beep()
        dialog = QDialog(self)
        dialog.setWindowTitle("Next Drilling Round")
        dialog.setModal(True)

        layout = QVBoxLayout(dialog)
        label = QLabel()
        progress = QProgressBar()
        progress.setRange(0, 1000)
        progress.setValue(0)
        change_button = QPushButton("Change next target depth")
        pause_button = QPushButton("Pause")
        layout.addWidget(label)
        layout.addWidget(progress)
        layout.addWidget(change_button)
        layout.addWidget(pause_button)

        started_at = time.monotonic()
        paused = {"value": False}
        target_depth = {"value": target_depth_mm}

        def pause_countdown() -> None:
            paused["value"] = True
            timer.stop()
            dialog.reject()

        def update_countdown() -> None:
            elapsed_s = max(0.0, time.monotonic() - started_at)
            remaining_s = max(0.0, duration_s - elapsed_s)
            label.setText(
                f"Will start a new round to drill to {target_depth['value']:.3f} mm in {remaining_s:0.1f} s."
            )
            progress.setValue(int((elapsed_s / duration_s) * 1000))
            if remaining_s <= 0.0:
                timer.stop()
                dialog.accept()

        def change_target_depth() -> None:
            edit_dialog = QDialog(dialog)
            edit_dialog.setWindowTitle("Next Target Depth")
            edit_layout = QGridLayout(edit_dialog)
            edit_layout.addWidget(QLabel("Next target depth (mm)"), 0, 0)
            edit_box = QLineEdit(f"{target_depth['value']:.3f}")
            edit_layout.addWidget(edit_box, 0, 1)
            buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
            buttons.accepted.connect(edit_dialog.accept)
            buttons.rejected.connect(edit_dialog.reject)
            edit_layout.addWidget(buttons, 1, 0, 1, 2)
            if edit_dialog.exec() != QDialog.Accepted:
                return
            try:
                value = float(edit_box.text())
            except ValueError:
                QMessageBox.warning(dialog, "Next Target Depth", "Enter a numeric depth in mm.")
                return
            value = max(0.0, min(value, max(0.0, self.drill_depth.value())))
            target_depth["value"] = value
            self.current_target_depth_mm = value
            self.update_current_target_depth_label()
            update_countdown()

        timer = QTimer(dialog)
        timer.timeout.connect(update_countdown)
        change_button.clicked.connect(change_target_depth)
        pause_button.clicked.connect(pause_countdown)
        update_countdown()
        timer.start(100)
        accepted = dialog.exec() == QDialog.Accepted
        timer.stop()
        return accepted and not paused["value"]

    def stop_drilling_round(self) -> None:
        self.drill_stop_requested.set()
        try:
            self.controller.stop()
        except Exception:
            pass
        self.set_status("Stopping drilling round.")

    def _should_abort_drilling(self) -> bool:
        return self.drill_pause_requested.is_set() or self.drill_stop_requested.is_set()

    def _continuous_round_substep_count(
        self,
        surface_targets: list[tuple[float, float, float]],
        frozen_points: list[bool],
        traversal_order: list[int],
        path_step_mm: float,
    ) -> int:
        total = 0
        previous_index: int | None = None
        for index in traversal_order:
            if frozen_points[index]:
                previous_index = None
                continue
            if previous_index is not None and index != previous_index:
                start_ap, start_ml, _start_dv = surface_targets[previous_index]
                end_ap, end_ml, _end_dv = surface_targets[index]
                total += max(1, int(math.ceil(math.hypot(end_ap - start_ap, end_ml - start_ml) / path_step_mm)))
            previous_index = index
        return max(1, total)

    def _continuous_round_axis_travel_mm(
        self,
        surface_targets: list[tuple[float, float, float]],
        frozen_points: list[bool],
        traversal_order: list[int],
    ) -> float:
        total = 0.0
        previous_index: int | None = None
        for index in traversal_order:
            if frozen_points[index]:
                previous_index = None
                continue
            if previous_index is not None and index != previous_index:
                start_ap, start_ml, _start_dv = surface_targets[previous_index]
                end_ap, end_ml, _end_dv = surface_targets[index]
                total += abs(end_ap - start_ap) + abs(end_ml - start_ml)
            previous_index = index
        return total

    def _continuous_round_path_step_mm(
        self,
        surface_targets: list[tuple[float, float, float]],
        frozen_points: list[bool],
        traversal_order: list[int],
        round_time_seconds: float,
    ) -> float:
        axis_travel_mm = self._continuous_round_axis_travel_mm(surface_targets, frozen_points, traversal_order)
        # Benchmark-derived typical time for one AP/ML nudge including UI/readback overhead.
        seconds_per_axis_nudge = 0.85
        required_step = axis_travel_mm * seconds_per_axis_nudge / max(round_time_seconds, 1.0)
        for candidate in (0.05, 0.1, 0.2, 0.5, 1.0):
            if required_step <= candidate:
                return candidate
        return 1.0

    def _mark_continuous_round_point(self, index: int, target_depth: float, point_count: int) -> None:
        if index < len(self.drilled_depths):
            self.drilled_depths[index] = target_depth
        if index == 0 and point_count < len(self.drilled_depths):
            self.drilled_depths[point_count] = target_depth
        self.active_depth_ratio = max(
            0.0,
            min(1.0, target_depth / max(getattr(self,"pulsed_drill_thickness_mm",1.0), 0.001)),
        )
        self.redraw_signal.emit()
        self.drill_progress_signal.emit(index + 1)

    def _follow_continuous_round_segment(
        self,
        surface_targets: list[tuple[float, float, float]],
        start_index: int,
        end_index: int,
        target_depth: float,
        path_step_mm: float,
        planar_tolerance_mm: float,
        dv_tolerance_mm: float,
        completed_substeps: int,
        total_substeps: int,
        round_started_at: float,
        round_time_seconds: float,
        point_count: int,
    ) -> int:
        start_ap, start_ml, start_surface_dv = surface_targets[start_index]
        end_ap, end_ml, end_surface_dv = surface_targets[end_index]
        distance = math.hypot(end_ap - start_ap, end_ml - start_ml)
        substeps = max(1, int(math.ceil(distance / path_step_mm)))
        for substep in range(1, substeps + 1):
            if self._should_abort_drilling():
                break
            fraction = substep / substeps
            ap = start_ap + (end_ap - start_ap) * fraction
            ml = start_ml + (end_ml - start_ml) * fraction
            surface_dv = start_surface_dv + (end_surface_dv - start_surface_dv) * fraction
            target_dv = surface_dv + target_depth
            self.active_surface_dv = surface_dv
            self.status_signal.emit(
                f"Continuous cutting at {int(((end_index % point_count) / max(1, point_count)) * 100)}%"
            )
            self.controller.move_to_position_nudged(
                ap,
                ml,
                target_dv,
                step_mm=path_step_mm,
                planar_tolerance=planar_tolerance_mm,
                dv_tolerance=dv_tolerance_mm,
                stop_requested=self._should_abort_drilling,
                status_callback=None,
                dwell_seconds=0.0,
            )
            completed_substeps += 1
            target_elapsed = round_time_seconds * (completed_substeps / total_substeps)
            while not self._should_abort_drilling():
                remaining = target_elapsed - (time.monotonic() - round_started_at)
                if remaining <= 0.0:
                    break
                time.sleep(min(0.05, remaining))
        return completed_substeps

    def _preflight_pulsed_drilling(self,surfaces,current_depths,target_depths,frozen,seconds,center):
        if self.drilling_mode_combo.currentData() == "boreholes":
            holes = pulsed_protocol.sample_boreholes(surfaces, self.hole_spacing_mm.value(), self.frozen_points)
            plan = pulsed_protocol.borehole_drilling_plan(
                self.controller.get_current_axis_position(), holes, current_depths, target_depths,
                self.drill_clearance_axis_dv, self.pulsed_clearance_mm, center, self.pulsed_drill_rate,
                self.delay_at_depth.value(),
            )
        else:
            plan=pulsed_protocol.drilling_plan(self.controller.get_current_axis_position(),surfaces,current_depths,
                target_depths,frozen,self.drill_clearance_axis_dv,self.pulsed_clearance_mm,center,seconds,
                self.pulsed_drill_rate,self.delay_at_depth.value())
        checked=[]
        for event in plan:
            if event.target is None:continue
            checked.append(event.target)
            if event.surface_dv is not None:
                retract=(*event.target[:2],min(event.target[2],event.surface_dv-self.pulsed_clearance_mm,self.drill_clearance_axis_dv))
                checked.extend(pulsed_protocol.line(event.target,retract,1))
                checked.extend(pulsed_protocol.line(retract,event.target,1))
        self.controller.validate_axis_path(checked)
        return plan

    def _run_pulsed_drilling(self,surfaces,current_depths,target_depths,frozen,seconds,center):
        outcome="completed"
        try:
            if not self.controller.supports_drilling_protocol:raise StereoDriveError('Pulsed workflow not enabled')
            if not self.controller.reported_drill_state():raise StereoDriveError('Reported drill power is OFF')
            if self.drilling_mode_combo.currentData() == "boreholes":
                holes = pulsed_protocol.sample_boreholes(surfaces, self.hole_spacing_mm.value(), self.frozen_points)
                plan=self._preflight_pulsed_drilling(surfaces,current_depths,target_depths,frozen,seconds,center)
                count = len(holes)
                completion_phase = "borehole_complete"
            else:
                plan=self._preflight_pulsed_drilling(surfaces,current_depths,target_depths,frozen,seconds,center)
                count=len(surfaces)-1
                completion_phase = "point_complete"
            position_update = {"time": 0.0, "phase": None, "point_index": None}
            def on_event(event):
                if event.surface_dv is not None:self.active_surface_dv=event.surface_dv
                if event.target is not None:
                    now = time.monotonic()
                    transition = (event.phase != position_update["phase"]
                                  or event.point_index != position_update["point_index"])
                    if transition or now - position_update["time"] >= 0.1:
                        # Each target is reached and verified before execute()
                        # calls on_event. Forward it to the GUI so the map
                        # marker follows movement between closely spaced holes.
                        self.validation_move_position_signal.emit(tuple(event.target))
                        position_update.update(time=now, phase=event.phase,
                                               point_index=event.point_index)
                if (event.phase == "borehole_drill" and event.point_index is not None
                        and event.surface_dv is not None and event.target is not None):
                    index = event.point_index
                    if index < len(self.borehole_depths):
                        # This target has been reached and verified. Preserve
                        # partial depth so pause/retract resumes from the last
                        # completed microstep rather than the top of the hole.
                        verified_depth = max(0.0, event.target[2] - event.surface_dv)
                        self.borehole_depths[index] = max(self.borehole_depths[index], verified_depth)
                        self.active_depth_ratio = max(
                            0.0,
                            min(1.0, verified_depth / max(self.pulsed_drill_thickness_mm, 0.001)),
                        )
                if event.phase == "borehole_complete" and event.point_index is not None:
                    index = event.point_index
                    if index < len(self.borehole_depths):
                        self.borehole_depths[index] = float(event.depth_mm or 0.0)
                    self.active_depth_ratio = max(
                        0.0,
                        min(1.0, float(event.depth_mm or 0.0) / max(self.pulsed_drill_thickness_mm, 0.001)),
                    )
                    self.redraw_signal.emit()
                    completed_holes[0] += 1
                    self.drill_progress_signal.emit(completed_holes[0])
                elif event.phase == completion_phase and event.point_index is not None:
                    self._mark_continuous_round_point(event.point_index,event.depth_mm,count)
                phase_messages = {
                    "approach": "Moving to the next craniotomy point…",
                    "surface": "Moving to the skull surface…",
                    "enter": "Drilling down at a craniotomy point…",
                    "cut": "Drilling around the craniotomy…",
                    "return_center": "Returning above the craniotomy center…",
                    "depth_hold": "Waiting at depth",
                }
                borehole_verbs = {
                    "borehole_approach": "Approaching",
                    "borehole_drill": "Drilling",
                    "borehole_complete": "Completed",
                    "borehole_retract": "Retracting",
                }
                if event.phase in borehole_verbs and event.point_index is not None:
                    circuit_position = min(99, event.point_index * 100 // max(1, count))
                    status = (
                        f"{borehole_verbs[event.phase]} burr hole "
                        f"{event.point_index + 1}/{count} {circuit_position}%"
                    )
                elif event.phase == "point_complete" and event.point_index is not None:
                    status = f"Completed craniotomy point {event.point_index + 1} of {count}."
                else:
                    status = phase_messages.get(event.phase, "Drilling in progress…")
                self.status_signal.emit(status)
            completed_holes = [0]
            pulsed_protocol.execute(self.controller,plan,stop_requested=self.drill_stop_requested.is_set,
                pause_requested=self.drill_pause_requested.is_set,retract_on_pause=True,on_event=on_event,
                catch_up_phases={"borehole_drill"} if completion_phase == "borehole_complete" else ())
        except pulsed_protocol.PulsePaused:
            outcome="paused"
            try:
                current=self.controller.get_current_axis_position()
                surface=self.active_surface_dv if self.active_surface_dv is not None else current[2]
                target=min(current[2],surface-self.pulsed_clearance_mm,self.drill_clearance_axis_dv)
                self.controller.move_axis_to_target('DV',target,step_mm=1,dwell_seconds=0,
                    stop_requested=self.drill_stop_requested.is_set)
                self.controller.turn_drill_off()
                self.status_signal.emit("Drilling paused. The tool is retracted and the drill is off; turn it on before continuing.")
            except Exception as exc:
                outcome="error";self.status_signal.emit(str(exc))
        except Exception as exc:
            outcome="stopped" if self.drill_stop_requested.is_set() else "error"
            self.status_signal.emit(str(exc))
        finally:
            if outcome in ("stopped","error"):
                try:self.controller.stop();self.controller.wait_until_stopped()
                except Exception as exc:outcome="error";self.status_signal.emit(str(exc))
            self.drill_pause_requested.clear();self.drill_stop_requested.clear()
            self.drill_round_started_at=None;self.drill_round_target_seconds=0
            self.active_surface_dv=self.active_depth_ratio=None
            self.drill_round_finished_signal.emit(outcome)

    def _run_drilling_round(
        self,
        surface_targets: list[tuple[float, float, float]],
        current_depths: list[float],
        target_depths: list[float],
        frozen_points: list[bool],
        round_time_seconds: float,
        depth_mm: float,
        center_above_position: tuple[float, float, float],
    ) -> None:
        if getattr(self.controller,"pulsed_protocol",False):
            self._run_pulsed_drilling(surface_targets,current_depths,target_depths,frozen_points,round_time_seconds,center_above_position)
            return
        point_count = max(1, len(surface_targets) - 1)
        outcome = "completed"
        try:
            if not getattr(self.controller, "supports_drilling_protocol", True):
                raise StereoDriveError("Direct USB continuous drilling profiles are not validated.")
            if not self.controller.reported_drill_state():
                raise StereoDriveError("Drill power is no longer reported ON; stopping before drilling movement.")
            if point_count <= 0:
                return
            needs_drilling = [
                (not frozen_points[index]) and current_depths[index] + 0.0005 < target_depths[index]
                for index in range(point_count)
            ]
            if not any(needs_drilling):
                return
            first_index = next(index for index, needed in enumerate(needs_drilling) if needed)
            traversal_order = [(first_index + offset) % point_count for offset in range(point_count + 1)]
            path_step_mm = self._continuous_round_path_step_mm(
                surface_targets,
                frozen_points,
                traversal_order,
                round_time_seconds,
            )
            planar_tolerance_mm = max(0.015, min(0.08, path_step_mm * 0.25))
            dv_tolerance_mm = max(0.02, min(0.05, path_step_mm * 0.25))
            self.status_signal.emit("Preparing the path around the craniotomy…")
            total_substeps = self._continuous_round_substep_count(
                surface_targets,
                frozen_points,
                traversal_order,
                path_step_mm,
            )
            completed_substeps = 0
            round_started_at = time.monotonic()
            at_cutting_depth = False
            previous_index: int | None = None

            for order_position, index in enumerate(traversal_order):
                if self._should_abort_drilling():
                    break
                ap, ml, surface_dv = surface_targets[index]
                current_depth = current_depths[index]
                target_depth = target_depths[index]
                if frozen_points[index]:
                    if at_cutting_depth and self.active_surface_dv is not None:
                        self.status_signal.emit("Retracting before passing the frozen section…")
                        self.controller.move_axis_to_target(
                            "DV",
                            self.active_surface_dv - 2.0,
                            step_mm=5.0,
                            stop_requested=self._should_abort_drilling,
                            status_callback=None,
                            dwell_seconds=0.005,
                        )
                    self.drill_progress_signal.emit(index + 1)
                    at_cutting_depth = False
                    previous_index = None
                    continue
                if not at_cutting_depth:
                    current_dv_target = surface_dv + current_depth
                    target_dv = surface_dv + target_depth
                    self.active_surface_dv = surface_dv
                    self.active_depth_ratio = max(
                        0.0,
                        min(
                            1.0,
                            current_depth
                            / max(self.skull_thickness_mm.value(), self.current_target_depth_mm, 0.001),
                        ),
                    )
                    self.redraw_signal.emit()
                    self.status_signal.emit(
                        f"Moving to the next craniotomy point ({int(order_position / max(1, point_count) * 100)}%)."
                    )
                    self._approach_axis_position((ap, ml, current_dv_target),
                        min(surface_dv - 2.0, self.drill_clearance_axis_dv), self._should_abort_drilling)
                    self.controller.wait_for_axis_position(
                        ap,
                        ml,
                        current_dv_target,
                        tolerance_mm=0.02,
                        timeout_seconds=60.0,
                        poll_seconds=0.1,
                        stop_requested=self._should_abort_drilling,
                    )
                    self.status_signal.emit("Drilling down to the planned depth…")
                    dwell_seconds = 0.005 / max(self.drill_rate_mm_per_s.value(), 0.001)
                    self.controller.move_axis_to_target(
                        "DV",
                        target_dv,
                        step_mm=0.005,
                        stop_requested=self._should_abort_drilling,
                        status_callback=None,
                        dwell_seconds=dwell_seconds,
                    )
                    delay_deadline = time.monotonic() + self.delay_at_depth.value()
                    while not self._should_abort_drilling():
                        remaining_delay = delay_deadline - time.monotonic()
                        if remaining_delay <= 0.0:
                            break
                        self.status_signal.emit("Waiting at depth")
                        time.sleep(min(0.05, remaining_delay))
                    if self._should_abort_drilling():
                        break
                    at_cutting_depth = True
                    previous_index = index
                    self._mark_continuous_round_point(index, target_depths[index], point_count)
                    continue
                if previous_index is None:
                    previous_index = index
                    continue
                if index == previous_index:
                    continue
                completed_substeps = self._follow_continuous_round_segment(
                    surface_targets,
                    previous_index,
                    index,
                    target_depth,
                    path_step_mm,
                    planar_tolerance_mm,
                    dv_tolerance_mm,
                    completed_substeps,
                    total_substeps,
                    round_started_at,
                    round_time_seconds,
                    point_count,
                )
                self._mark_continuous_round_point(index, target_depth, point_count)
                previous_index = index
            if not self._should_abort_drilling():
                center_ap, center_ml, center_dv = center_above_position
                self.status_signal.emit("Round complete. Returning above craniotomy center.")
                self._approach_axis_position((center_ap, center_ml, center_dv),
                                             self.drill_clearance_axis_dv, self._should_abort_drilling)
                self.controller.wait_for_axis_position(
                    center_ap,
                    center_ml,
                    center_dv,
                    tolerance_mm=0.02,
                    timeout_seconds=60.0,
                    poll_seconds=0.1,
                    stop_requested=self._should_abort_drilling,
                )
                if not self._should_abort_drilling():
                    self.status_signal.emit("Drilling round complete. Returned above craniotomy center.")
        except Exception as exc:
            if not self._should_abort_drilling():
                outcome = "error"
                self.status_signal.emit(str(exc))
        finally:
            if outcome == "error" or self.drill_stop_requested.is_set():
                try:
                    self.controller.stop()
                    self.controller.wait_until_stopped()
                except Exception as stop_exc:
                    outcome = "error"
                    self.status_signal.emit(f"Stop confirmation failed: {stop_exc}")
            if self.drill_pause_requested.is_set() and not self.drill_stop_requested.is_set():
                outcome = "paused"
                try:
                    retract_dv = (self.active_surface_dv - 2.0) if self.active_surface_dv is not None else -2.0
                    self.controller.move_axis_to_target(
                        "DV",
                        retract_dv,
                        step_mm=5.0,
                        stop_requested=None,
                        status_callback=None,
                        dwell_seconds=0.005,
                    )
                    self.status_signal.emit("Drilling paused 2 mm above surface.")
                except Exception as retract_exc:
                    outcome = "error"
                    try:
                        self.controller.stop()
                        self.controller.wait_until_stopped()
                    except Exception as stop_exc:
                        self.status_signal.emit(f"Stop confirmation failed: {stop_exc}")
                    self.status_signal.emit(str(retract_exc))
                self.drill_pause_requested.clear()
            elif self.drill_stop_requested.is_set():
                if outcome != "error":
                    outcome = "stopped"
                    self.status_signal.emit("Drilling round stopped; stable Axis position confirmed.")
                self.drill_stop_requested.clear()
            self.drill_round_started_at = None
            self.drill_round_target_seconds = 0.0
            self.active_surface_dv = None
            self.active_depth_ratio = None
            self.active_drill_depth_mm = None
            self.drill_thread = None
            self.redraw_signal.emit()
            self.drill_round_finished_signal.emit(outcome)

    def redraw_views(self, current_point: tuple[float, float] | None = None) -> None:
        top_points: list[tuple[float, float, float]] = []
        skull_thickness_mm = max(self.skull_thickness_mm.value(), 0.001)
        depth_scale_max_mm = max(skull_thickness_mm, self.current_target_depth_mm, 0.001)
        current_depth_ratio = self.active_depth_ratio
        map_trajectory = self.trajectory if self.craniotomy_coordinate_system == "bregma" else []
        for index, (ap, ml, _dv) in enumerate(map_trajectory):
            depth_mm = self.drilled_depths[index] if index < len(self.drilled_depths) else 0.0
            point_depth_ratio = max(0.0, min(1.0, depth_mm / depth_scale_max_mm))
            display_ap, display_ml = self._project_map_position(ap, ml, self.craniotomy_coordinate_system)
            top_points.append((display_ml, display_ap, point_depth_ratio))
        top_seeds = []
        for seed in self.seeds if self.craniotomy_coordinate_system == "bregma" else []:
            display_ap, display_ml = self._project_map_position(seed.ap, seed.ml, self.craniotomy_coordinate_system)
            top_seeds.append((display_ml, display_ap, seed.dv is not None))
        borehole_points = []
        if self.drilling_mode_combo.currentData() == "boreholes":
            borehole_pattern = self._ensure_borehole_state()
            borehole_points = [
                (display_ml, display_ap, self.borehole_depths[index], _frozen)
                for index, (ap, ml, _surface_dv, _frozen) in enumerate(borehole_pattern)
                for display_ap, display_ml in [self._project_map_position(ap, ml, self.craniotomy_coordinate_system)]
            ]
        if current_point is None and (self.seeds or self.injection_sites or self.top_view.overlay_image is not None):
            try:
                current_ap, current_ml, current_dv = self.controller.get_current_axis_position()
                if self.coordinate_mode == "bregma":
                    current_ap, current_ml, current_dv = self._axis_to_bregma((current_ap, current_ml, current_dv))
                current_point = (current_ml, current_ap)
            except Exception:
                current_point = None
        needle_point = self._needle_map_point()
        if self.drill_thread is not None and self.drill_thread.is_alive() and self.active_surface_dv is not None:
            try:
                _current_ap, _current_ml, current_dv = self.controller.get_current_axis_position()
                current_depth_mm = max(0.0, current_dv - self.active_surface_dv)
                computed_ratio = max(0.0, min(1.0, current_depth_mm / depth_scale_max_mm))
                if self.active_depth_ratio is None or abs(computed_ratio - self.active_depth_ratio) >= 0.0005:
                    self.active_depth_ratio = computed_ratio
                current_depth_ratio = self.active_depth_ratio
            except Exception:
                current_depth_ratio = self.active_depth_ratio
        self.depth_legend.set_depth_scale(skull_thickness_mm, self.current_target_depth_mm)
        self.depth_legend.set_current_depth_ratio(current_depth_ratio)
        self._update_round_status_labels()
        self.top_view.set_data(
            top_points,
            top_seeds,
            frozen_points=self.frozen_points,
            current_point=current_point,
            anchor_point=(self.anchor_bregma[1], self.anchor_bregma[0])
            if self.coordinate_mode == "bregma" and self.anchor_bregma is not None else None,
            bregma_point=(0.0, 0.0)
            if self.coordinate_mode == "bregma" and self.bregma_axis is not None else None,
            selected_seed_index=self.selected_craniotomy_point_index,
            borehole_points=borehole_points,
            quick_locations=[
                (name, display_ml, display_ap)
                for name, location in self.quick_locations.items()
                if location.coordinate_system == "bregma"
                for display_ap, display_ml in [
                    self._project_map_position(location.ap, location.ml, "bregma")
                ]
            ],
        )
        self.set_craniotomy_surface_btn.setEnabled(
            bool(self.seeds) and self.bregma_axis is not None and self.craniotomy_coordinate_system == "bregma"
        )
        show_craniotomy = self.show_craniotomy_on_injection_map.isChecked()
        injection_site_points = []
        for site in self.injection_sites if self.injection_sites_coordinate_system == "bregma" else []:
            display_ap, display_ml = self._project_map_position(site.ap, site.ml, self.injection_sites_coordinate_system)
            injection_site_points.append((display_ml, display_ap))
        focus_points = [(point[0], point[1]) for point in top_points]
        if self.injection_sites_zoom_combo.currentIndex() == 1:
            focus_points = injection_site_points
        elif self.injection_sites_zoom_combo.currentIndex() == 2:
            focus_points = []
        if needle_point is not None:
            focus_points = list(focus_points) + [needle_point]
        self.injection_sites_view.set_data(
            top_points if show_craniotomy else [],
            [],
            frozen_points=self.frozen_points,
            current_point=current_point,
            needle_point=needle_point,
            injection_sites=injection_site_points,
            anchor_point=(self.anchor_bregma[1], self.anchor_bregma[0])
            if self.coordinate_mode == "bregma" and self.anchor_bregma is not None else None,
            bregma_point=(0.0, 0.0)
            if self.coordinate_mode == "bregma" and self.bregma_axis is not None else None,
            borehole_points=borehole_points if show_craniotomy else [],
            quick_locations=[
                (name, display_ml, display_ap)
                for name, location in self.quick_locations.items()
                if location.coordinate_system == "bregma"
                for display_ap, display_ml in [
                    self._project_map_position(location.ap, location.ml, "bregma")
                ]
            ],
        )
        self.injection_sites_view.set_view_focus_points(focus_points or None)
        self.update_seed_selector_label()

    def _project_map_position(self, ap: float, ml: float, frame: str) -> tuple[float, float]:
        if self.coordinate_mode == "axis" and self.bregma_axis is not None and frame == "bregma":
            return self.bregma_axis[0] + ap, self.bregma_axis[1] + ml
        return ap, ml

    def _needle_map_point(self) -> tuple[float, float] | None:
        """Return the displayed (ML, AP) needle position for the Injection map.

        Bregma, Lambda, Anchor and API calibration remain defined by the drill
        reference. Only the Injection-view marker receives this fixed AP/ML
        offset; DV is deliberately not inferred because pipette lengths vary.
        """
        if self.bregma_axis is None:
            return None
        try:
            drill_axis = tuple(self.controller.get_current_axis_position())
            drill_bregma = self._axis_to_bregma(drill_axis)
            needle_ap = drill_bregma[0] + NEEDLE_OFFSET_AP_MM
            needle_ml = drill_bregma[1] + NEEDLE_OFFSET_ML_MM
            display_ap, display_ml = self._project_map_position(needle_ap, needle_ml, "bregma")
            return display_ml, display_ap
        except Exception:
            return None

    def _format_duration(self, seconds: float) -> str:
        total_seconds = max(0, int(round(seconds)))
        minutes, secs = divmod(total_seconds, 60)
        hours, minutes = divmod(minutes, 60)
        if hours > 0:
            return f"{hours:d}:{minutes:02d}:{secs:02d}"
        return f"{minutes:02d}:{secs:02d}"

    def _update_round_status_labels(self) -> None:
        is_boreholes = self.drilling_mode_combo.currentData() == "boreholes"
        if self.drill_round_started_at is None:
            if is_boreholes:
                self.round_elapsed_label.setText("Elapsed: --:--")
                self.round_percent_label.setText("Burr holes complete: --%")
            else:
                self.round_elapsed_label.setText("Circuit elapsed: --:--")
                self.round_percent_label.setText("Circuit complete: --%")
            return
        elapsed = max(0.0, time.monotonic() - self.drill_round_started_at)
        if is_boreholes:
            total_points = max(1, sum(not hole[3] for hole in self._ensure_borehole_state()))
            percent = min(100.0, (self.drill_completed_points / total_points) * 100.0)
            self.round_elapsed_label.setText(f"Elapsed: {self._format_duration(elapsed)}")
            self.round_percent_label.setText(f"Burr holes complete: {percent:.0f}%")
            return
        if self.drill_round_target_seconds <= 0:
            self.round_elapsed_label.setText("Circuit elapsed: --:--")
            self.round_percent_label.setText("Circuit complete: --%")
            return
        total_points = max(1, len(self.trajectory))
        percent = min(100.0, (self.drill_completed_points / total_points) * 100.0)
        self.round_elapsed_label.setText(f"Circuit elapsed: {self._format_duration(elapsed)}")
        self.round_percent_label.setText(f"Circuit complete: {percent:.0f}%")


def main() -> None:
    import argparse
    parser=argparse.ArgumentParser(description="Direct USB planner: try saved calibrated USB connection, then fall back to simulation")
    parser.add_argument("--live",action="store_true",help="Compatibility flag; hardware connection is attempted automatically")
    parser.add_argument("--simulation",action="store_true",help="Skip USB and start the in-memory simulator")
    args=parser.parse_args()
    app = QApplication(sys.argv)
    global _active_event_log
    _active_event_log = EventLog(_user_app_data_root() / "app-events.jsonl")
    _install_exception_event_logging()
    _active_event_log.write("app.process_start", process_id=os.getpid(),
                            requested_mode="simulation" if args.simulation else "live_or_simulation_fallback")
    app.setApplicationName("Craniotomy Planner")
    application_font = QFont("Segoe UI")
    application_font.setPointSize(9)
    app.setFont(application_font)
    live_root=_user_app_data_root()/"DirectUSB"/"live"
    simulation_root=_user_app_data_root()/"DirectUSB"/"simulation"
    legacy_live=Path.home()/"Documents"/"Neurostar_Master"/"Configs"/"DirectUSB"/"live"
    for name in ("direct-control.json", "api-state.json"):
        _copy_legacy_user_file(legacy_live/name, live_root/name)
    legacy_simulation=Path.home()/"Documents"/"Neurostar_Master"/"Configs"/"DirectUSB"/"simulation"
    _copy_legacy_user_file(legacy_simulation/"direct-control.json", simulation_root/"direct-control.json")
    lock_root=simulation_root if args.simulation else live_root
    lock_root.mkdir(parents=True,exist_ok=True)
    instance_lock=QLockFile(str(lock_root/"planner.lock"))
    instance_lock.setStaleLockTime(0)
    if not instance_lock.tryLock(0):
        QMessageBox.warning(None,"Already open","A direct planner is already running.");return
    controller=StereoDriveController(live=not args.simulation)
    startup_failure=None
    try:
        if not args.simulation:
            profile_path=live_root/"direct-control.json"
            state_path=live_root/"api-state.json"
            try:
                profile=json.loads(profile_path.read_text(encoding="utf-8"))
                from stereodrive_api import Calibration
                calibration=Calibration(**profile["calibration"])
                calibration.reference(dict(AP=5225,ML=5225,DV=5225,PISTON=161.36))
                history=None
                controller.connect(calibration,history,state_path,
                    allow_dv=True,allow_piston=True,allow_drill=True,
                    speed=int(profile.get("speed_mm_s",2)),allow_pulsed=True,
                    travel_limits=profile.get("travel_limits"))
            except Exception as exc:
                startup_failure=str(exc)
                _active_event_log.write("startup.live_connection_failed", error_type=type(exc).__name__, error=str(exc))
                controller.close()
                controller=StereoDriveController(live=False)
        window=CraniotomyWindow(controller)
    except Exception as exc:
        _active_event_log.write("startup.failed", error_type=type(exc).__name__, error=str(exc),
                                traceback=traceback.format_exc())
        instance_lock.unlock()
        QMessageBox.warning(None,"Direct USB setup",f"Planner could not start: {exc}")
        return
    if startup_failure is not None:
        instance_lock.unlock()
        simulation_lock=QLockFile(str(simulation_root/"planner.lock"))
        simulation_lock.setStaleLockTime(0)
        if not simulation_lock.tryLock(0):
            controller.close()
            QMessageBox.warning(None,"Already open","A direct planner is already running.")
            return
        instance_lock=simulation_lock
        window.setWindowTitle("Neurostar — Direct USB API Planner · SIMULATION")
        window.set_status(f"USB connection unavailable — SIMULATION active. {startup_failure}")
        QTimer.singleShot(0,lambda:QMessageBox.warning(window,"Simulation mode",
            "USB could not be connected with the saved calibrated state. The planner is running in simulation; no hardware commands will be sent.\n\n"+startup_failure))
    window.instance_lock = instance_lock
    window.showMaximized()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
