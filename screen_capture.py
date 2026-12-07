from __future__ import annotations

import ctypes
import time
from dataclasses import dataclass
from pathlib import Path
from threading import Event
from typing import Any, ClassVar, Iterable

import mss
import numpy as np
from PIL import Image


@dataclass(frozen=True)
class MonitorInfo:
    index: int
    left: int
    top: int
    width: int
    height: int

    max_click_ratio: ClassVar[float] = 0.99

    @property
    def right(self) -> int:
        return self.left + self.width

    @property
    def bottom(self) -> int:
        return self.top + self.height

    @property
    def rect(self) -> tuple[int, int, int, int]:
        return (self.left, self.top, self.right, self.bottom)

    def point_from_ratio(self, x_ratio: float, y_ratio: float) -> tuple[int, int]:
        clamped_x = min(max(x_ratio, 0.01), self.max_click_ratio)
        clamped_y = min(max(y_ratio, 0.01), self.max_click_ratio)
        x = self.left + int(round(self.width * clamped_x))
        y = self.top + int(round(self.height * clamped_y))
        return x, y


@dataclass(frozen=True)
class WindowCandidate:
    hwnd: int
    title: str
    process_name: str
    rect: tuple[int, int, int, int]
    overlap_area: int


@dataclass(frozen=True)
class StabilizationResult:
    enabled: bool
    triggered: bool
    waited_seconds: float
    last_score: float | None
    timed_out: bool


def get_monitors(monitor_type=MonitorInfo) -> list[MonitorInfo]:
    with mss.MSS() as screen:
        return [
            monitor_type(index, raw["left"], raw["top"], raw["width"], raw["height"])
            for index, raw in enumerate(screen.monitors)
        ]


def grab_monitor(monitor: MonitorInfo) -> Image.Image:
    with mss.MSS() as screen:
        shot = screen.grab(monitor.rect)
        return Image.frombytes("RGB", shot.size, shot.rgb)


def capture_monitor_png(monitor: MonitorInfo, output_dir: Path, sequence: int,
                        prefix: str = "slide_capture") -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    path = output_dir / f"{prefix}_{sequence:04d}.png"
    grab_monitor(monitor).save(path)
    return path


def grayscale_preview(image: Image.Image) -> np.ndarray:
    small = image.convert("L").resize((320, 180), Image.Resampling.BILINEAR)
    return np.asarray(small, dtype=np.int16)


def capture_monitor_preview(monitor: MonitorInfo) -> np.ndarray:
    return grayscale_preview(grab_monitor(monitor))


def array_difference_score(first: np.ndarray, second: np.ndarray) -> float:
    return float(np.abs(first - second).mean())


def image_difference_score(path_a: Path, path_b: Path) -> float:
    with Image.open(path_a) as first, Image.open(path_b) as second:
        return array_difference_score(grayscale_preview(first), grayscale_preview(second))


def wait_for_stability(monitor: MonitorInfo, *, stop_event: Event | None = None,
                       enabled: bool = True, timeout: float = 3.0, interval: float = 0.2,
                       threshold: float = 0.8) -> StabilizationResult:
    if not enabled or timeout <= 0:
        return StabilizationResult(enabled, False, 0.0, None, False)

    previous = capture_monitor_preview(monitor)
    interval = max(0.05, interval)
    waited = 0.0
    score = None
    moving = False
    while waited + interval <= timeout + 1e-9:
        if stop_event is None:
            time.sleep(interval)
        elif stop_event.wait(interval):
            return StabilizationResult(True, moving, waited, score, False)
        waited += interval
        current = capture_monitor_preview(monitor)
        score = array_difference_score(previous, current)
        if score <= threshold:
            return StabilizationResult(True, moving, waited, score, False)
        moving = True
        previous = current
    return StabilizationResult(True, moving, waited, score, True)


def overlap_area(rect_a: tuple[int, int, int, int], rect_b: tuple[int, int, int, int]) -> int:
    left = max(rect_a[0], rect_b[0])
    top = max(rect_a[1], rect_b[1])
    right = min(rect_a[2], rect_b[2])
    bottom = min(rect_a[3], rect_b[3])
    if right <= left or bottom <= top:
        return 0
    return (right - left) * (bottom - top)


def get_process_name_for_pid(pid: int) -> str:
    if pid <= 0:
        return ""

    process_query_limited_information = 0x1000
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    open_process = kernel32.OpenProcess
    open_process.argtypes = [ctypes.c_uint32, ctypes.c_int, ctypes.c_uint32]
    open_process.restype = ctypes.c_void_p
    close_handle = kernel32.CloseHandle
    close_handle.argtypes = [ctypes.c_void_p]
    query_image_name = kernel32.QueryFullProcessImageNameW
    query_image_name.argtypes = [ctypes.c_void_p, ctypes.c_uint32, ctypes.c_wchar_p, ctypes.POINTER(ctypes.c_uint32)]
    query_image_name.restype = ctypes.c_int

    handle = open_process(process_query_limited_information, 0, pid)
    if not handle:
        return ""

    try:
        buffer_size = ctypes.c_uint32(32768)
        buffer = ctypes.create_unicode_buffer(buffer_size.value)
        if query_image_name(handle, 0, buffer, ctypes.byref(buffer_size)):
            return Path(buffer.value).name
    except Exception:
        return ""
    finally:
        close_handle(handle)

    return ""


def enumerate_window_candidates(monitor: MonitorInfo, keywords: Iterable[str]) -> list[WindowCandidate]:
    try:
        import win32gui
        import win32process
    except ImportError:
        return []

    lowered_keywords = tuple(keyword.lower() for keyword in keywords)
    candidates: list[WindowCandidate] = []

    def callback(hwnd: int, _: Any) -> None:
        if not win32gui.IsWindowVisible(hwnd):
            return
        title = win32gui.GetWindowText(hwnd) or ""
        try:
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
        except Exception:
            pid = 0
        process_name = get_process_name_for_pid(int(pid))
        haystack = f"{title} {process_name}".lower()
        if not any(keyword in haystack for keyword in lowered_keywords):
            return
        rect = tuple(int(value) for value in win32gui.GetWindowRect(hwnd))
        area = overlap_area(rect, monitor.rect)
        if area <= 0:
            return
        candidates.append(
            WindowCandidate(
                hwnd=hwnd,
                title=title,
                process_name=process_name,
                rect=rect,
                overlap_area=area,
            )
        )

    win32gui.EnumWindows(callback, None)
    candidates.sort(key=lambda item: (item.overlap_area, len(item.title), len(item.process_name)), reverse=True)
    return candidates


def set_foreground_window(hwnd: int) -> tuple[bool, str]:
    try:
        import win32api
        import win32con
        import win32gui
        import win32process
    except ImportError as exc:
        return False, f"pywin32 window modules are not available: {exc}"

    if not win32gui.IsWindow(hwnd):
        return False, f"stored HWND {hwnd} is no longer a valid window"

    def show_and_raise() -> None:
        if win32gui.IsIconic(hwnd):
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        else:
            win32gui.ShowWindow(hwnd, win32con.SW_SHOW)
        win32gui.BringWindowToTop(hwnd)

    try:
        if win32gui.GetForegroundWindow() == hwnd:
            return True, "stored HWND was already the foreground window"

        show_and_raise()
        win32gui.SetForegroundWindow(hwnd)
        time.sleep(0.05)
        if win32gui.GetForegroundWindow() == hwnd:
            return True, "SetForegroundWindow succeeded"
    except Exception as exc:
        first_error = str(exc)
    else:
        first_error = "foreground window did not change"

    attached_threads: list[int] = []
    try:
        current_thread = win32api.GetCurrentThreadId()
        target_thread, _ = win32process.GetWindowThreadProcessId(hwnd)
        foreground_hwnd = win32gui.GetForegroundWindow()
        foreground_thread, _ = win32process.GetWindowThreadProcessId(foreground_hwnd) if foreground_hwnd else (0, 0)

        for thread_id in {int(target_thread), int(foreground_thread)}:
            if thread_id and thread_id != current_thread:
                win32process.AttachThreadInput(current_thread, thread_id, True)
                attached_threads.append(thread_id)

        show_and_raise()
        win32gui.SetForegroundWindow(hwnd)
        time.sleep(0.05)
        if win32gui.GetForegroundWindow() == hwnd:
            return True, "SetForegroundWindow succeeded after AttachThreadInput"
    except Exception as exc:
        return False, f"SetForegroundWindow failed ({first_error}); AttachThreadInput failed ({exc})"
    finally:
        try:
            current_thread = win32api.GetCurrentThreadId()
            for thread_id in attached_threads:
                win32process.AttachThreadInput(current_thread, thread_id, False)
        except Exception:
            pass

    foreground = win32gui.GetForegroundWindow()
    return False, f"SetForegroundWindow failed ({first_error}); foreground HWND is {foreground}"
