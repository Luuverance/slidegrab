from __future__ import annotations

import argparse
import tempfile
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable, Optional

import pyautogui

import screen_capture
from powerpoint import (
    InsertResult,
    PowerPointContext,
    add_blank_slide_at_end,
    attach_powerpoint,
    clear_slide,
    insert_picture_full_slide,
    is_slide_blank,
)
from screen_capture import (
    StabilizationResult,
    image_difference_score,
    set_foreground_window,
)


START_PPT_SLIDE_INDEX = 3
CAPTURE_MONITOR_INDEX = 1
MAX_SLIDES: Optional[int] = None

START_HOTKEY = "ctrl+alt+s"
ABORT_HOTKEY = "esc"
START_COUNTDOWN_SECONDS = 3

ADVANCE_KEY = "right"
WAIT_AFTER_ADVANCE_SECONDS = 1.2
WAIT_AFTER_FOCUS_SECONDS = 0.3
WAIT_BEFORE_SCREENSHOT_SECONDS = 0.2

FOCUS_MODE = "hwnd"
VALID_FOCUS_MODES = ("hwnd", "alt-tab", "click-safe")
GOOGLE_FOCUS_CLICK_X_RATIO = 0.05
GOOGLE_FOCUS_CLICK_Y_RATIO = 0.08

USE_STABILIZATION_WAIT = True
STABILIZATION_POLL_SECONDS = 0.2
MAX_STABILIZATION_WAIT_SECONDS = 2.5
STABILIZATION_CHANGE_THRESHOLD = 0.8

STOP_IF_SCREEN_UNCHANGED = False
SCREEN_CHANGE_THRESHOLD = 1.2

OVERWRITE_EXISTING = False
SAVE_AT_END = False
DRY_RUN = False

TEMP_SCREENSHOT_DIR = Path(tempfile.gettempdir()) / "google_slides_single_monitor_screenshots"


class MonitorInfo(screen_capture.MonitorInfo):
    max_click_ratio = 0.25


@dataclass(frozen=True)
class FocusAdvanceResult:
    focus_mode: str
    hwnd_focus_succeeded: bool
    foreground_is_google_slides: bool
    focus_detail: str
    fallback_used: Optional[str]
    mouse_click_used: bool
    click_coordinate: Optional[tuple[int, int]]
    advance_key_pressed: Optional[str]
    warning: Optional[str]


class HotkeyController:
    def __init__(self, start_hotkey: str, abort_hotkey: str) -> None:
        self.start_hotkey = start_hotkey
        self.abort_hotkey = abort_hotkey
        self.start_event = threading.Event()
        self.abort_event = threading.Event()
        self.start_hwnd: Optional[int] = None
        self.start_window_title = ""
        self._keyboard: Any = None
        self._hotkey_handles: list[Any] = []

    def start(self) -> bool:
        try:
            import keyboard

            self._keyboard = keyboard
            self._hotkey_handles.append(keyboard.add_hotkey(self.start_hotkey, self.request_start))
            self._hotkey_handles.append(keyboard.add_hotkey(self.abort_hotkey, self.request_abort))
            log(f"Start hotkey registered: {self.start_hotkey!r}")
            log(f"Abort hotkey registered: {self.abort_hotkey!r}")
            return True
        except Exception as exc:
            log(f"Could not register global hotkeys ({self.start_hotkey!r}, {self.abort_hotkey!r}): {exc}")
            return False

    def request_start(self) -> None:
        self.start_hwnd = get_foreground_window_handle()
        self.start_window_title = get_window_title(self.start_hwnd) if self.start_hwnd else ""
        self.start_event.set()
        log(f"Start hotkey pressed; stored Google Slides HWND={self.start_hwnd}, title={self.start_window_title!r}.")

    def request_abort(self) -> None:
        self.abort_event.set()
        log("Abort hotkey pressed.")

    def abort_requested(self) -> bool:
        return self.abort_event.is_set()

    def wait_for_start(self) -> bool:
        while not self.start_event.is_set():
            if self.abort_requested():
                return False
            time.sleep(0.05)
        return not self.abort_requested()

    def stop(self) -> None:
        if self._keyboard is None:
            return
        for handle in self._hotkey_handles:
            try:
                self._keyboard.remove_hotkey(handle)
            except Exception:
                pass


def log(message: str) -> None:
    print(f"[{time.strftime('%H:%M:%S')}] {message}", flush=True)


def ask_yes_no(prompt: str, default: bool = False) -> bool:
    suffix = " " if prompt.rstrip().lower().endswith("y/n") else " [y/N]: "
    answer = input(prompt + suffix).strip().lower()
    if not answer:
        return default
    return answer in {"y", "yes"}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Capture full-screen Google Slides from one laptop screen into active PowerPoint."
    )
    parser.add_argument("--max-slides", type=int, default=MAX_SLIDES)
    parser.add_argument(
        "--start-ppt-slide-index",
        "--start-slide",
        dest="start_ppt_slide_index",
        type=int,
        default=START_PPT_SLIDE_INDEX,
    )
    parser.add_argument(
        "--capture-monitor-index",
        "--monitor",
        dest="capture_monitor_index",
        type=int,
        default=CAPTURE_MONITOR_INDEX,
    )
    parser.add_argument("--advance-key", default=ADVANCE_KEY)
    parser.add_argument("--wait-after-advance", type=float, default=WAIT_AFTER_ADVANCE_SECONDS)
    parser.add_argument("--wait-after-focus", type=float, default=WAIT_AFTER_FOCUS_SECONDS)
    parser.add_argument("--wait-before-screenshot", type=float, default=WAIT_BEFORE_SCREENSHOT_SECONDS)
    parser.add_argument("--dry-run", action="store_true", default=DRY_RUN)
    parser.add_argument("--overwrite-existing", action="store_true", default=OVERWRITE_EXISTING)
    parser.add_argument("--save-at-end", action="store_true", default=SAVE_AT_END)
    parser.add_argument("--focus-mode", choices=VALID_FOCUS_MODES, default=FOCUS_MODE)
    parser.add_argument("--start-hotkey", default=START_HOTKEY)
    parser.add_argument("--abort-hotkey", default=ABORT_HOTKEY)
    parser.add_argument("--countdown", type=int, default=START_COUNTDOWN_SECONDS)
    parser.add_argument("--temp-dir", type=Path, default=TEMP_SCREENSHOT_DIR)
    parser.add_argument("--focus-click-x-ratio", type=float, default=GOOGLE_FOCUS_CLICK_X_RATIO)
    parser.add_argument("--focus-click-y-ratio", type=float, default=GOOGLE_FOCUS_CLICK_Y_RATIO)
    parser.add_argument("--screen-change-threshold", type=float, default=SCREEN_CHANGE_THRESHOLD)
    parser.add_argument("--disable-stabilization", action="store_true", default=not USE_STABILIZATION_WAIT)
    parser.add_argument("--stabilization-threshold", type=float, default=STABILIZATION_CHANGE_THRESHOLD)
    parser.add_argument("--stabilization-poll", type=float, default=STABILIZATION_POLL_SECONDS)
    parser.add_argument("--max-stabilization-wait", type=float, default=MAX_STABILIZATION_WAIT_SECONDS)
    return parser.parse_args()


def validate_args(args: argparse.Namespace) -> None:
    if args.start_ppt_slide_index < 1:
        raise ValueError("--start-ppt-slide-index must be 1 or greater.")
    if args.max_slides is not None and args.max_slides < 1:
        raise ValueError("--max-slides must be 1 or greater.")

    for attr in ("wait_after_advance", "wait_after_focus", "wait_before_screenshot"):
        if getattr(args, attr) < 0:
            raise ValueError(f"--{attr.replace('_', '-')} must be 0 or greater.")

    if args.max_stabilization_wait < 0:
        raise ValueError("--max-stabilization-wait must be 0 or greater.")
    if args.stabilization_poll <= 0:
        raise ValueError("--stabilization-poll must be greater than 0.")


def resolve_max_slides(args: argparse.Namespace) -> int:
    if args.max_slides is not None:
        return int(args.max_slides)

    while True:
        raw = input("How many slides should be captured? ").strip()
        try:
            value = int(raw)
        except ValueError:
            print("Please type a whole number, for example 80.")
            continue
        if value >= 1:
            args.max_slides = value
            return value
        print("Please type 1 or greater.")


def get_monitors() -> list[MonitorInfo]:
    return screen_capture.get_monitors(MonitorInfo)


def print_monitors(monitors: Iterable[MonitorInfo]) -> None:
    log("Detected monitors. Index 0 is the virtual desktop; use a physical monitor index when possible.")
    for monitor in monitors:
        label = "virtual desktop" if monitor.index == 0 else "physical monitor"
        print(
            f"  {monitor.index}: {label}, "
            f"left={monitor.left}, top={monitor.top}, "
            f"width={monitor.width}, height={monitor.height}"
        )


def select_monitor(monitors: list[MonitorInfo], capture_monitor_index: int) -> MonitorInfo:
    print_monitors(monitors)
    by_index = {monitor.index: monitor for monitor in monitors}
    if capture_monitor_index not in by_index:
        raise ValueError(
            f"Monitor index {capture_monitor_index} was not detected. "
            "Rerun with --capture-monitor-index using one of the printed indexes."
        )

    selected = by_index[capture_monitor_index]
    if selected.index == 0:
        log("Warning: monitor 0 captures the entire virtual desktop; a physical monitor index is usually safer.")
    log(
        f"Selected capture monitor {selected.index}: "
        f"left={selected.left}, top={selected.top}, width={selected.width}, height={selected.height}"
    )
    return selected


def capture_monitor_png(monitor: MonitorInfo, output_dir: Path, sequence: int) -> Path:
    return screen_capture.capture_monitor_png(monitor, output_dir, sequence, prefix="single_monitor_slide")


def ensure_slide_exists(presentation: Any, slide_index: int) -> int:
    created = 0
    while int(presentation.Slides.Count) < slide_index:
        add_blank_slide_at_end(presentation)
        created += 1
    return created


def get_target_slide(
    presentation: Any,
    start_index: int,
    next_search_index: int,
    overwrite_existing: bool,
) -> tuple[Any, int, str]:
    next_search_index = max(start_index, next_search_index)

    if overwrite_existing:
        created = ensure_slide_exists(presentation, next_search_index)
        slide = presentation.Slides(next_search_index)
        if is_slide_blank(slide):
            action = "created new blank slide" if created else "reused existing blank slide"
        else:
            clear_slide(slide)
            action = "cleared and reused existing slide"
        return slide, int(slide.SlideIndex), action

    slide_count = int(presentation.Slides.Count)
    if next_search_index > slide_count:
        ensure_slide_exists(presentation, next_search_index)
        slide = presentation.Slides(next_search_index)
        return slide, int(slide.SlideIndex), "created new blank slide"

    target_slide = presentation.Slides(next_search_index)
    if is_slide_blank(target_slide):
        return target_slide, int(target_slide.SlideIndex), "reused existing blank slide"

    for slide_index in range(next_search_index + 1, slide_count + 1):
        slide = presentation.Slides(slide_index)
        if is_slide_blank(slide):
            return slide, int(slide.SlideIndex), "reused next blank slide"

    slide = add_blank_slide_at_end(presentation)
    return slide, int(slide.SlideIndex), "created new blank slide at end"


def insert_or_log_dry_run(
    ctx: Optional[PowerPointContext],
    image_path: Path,
    next_search_index: int,
    args: argparse.Namespace,
) -> InsertResult:
    if args.dry_run:
        action = "dry run; PowerPoint not modified"
        log(
            "DRY RUN: would insert "
            f"{image_path.name} at/after PowerPoint slide {next_search_index}; PowerPoint was not modified."
        )
        return InsertResult(slide_index=next_search_index, action=action)

    if ctx is None:
        raise RuntimeError("PowerPoint context is missing.")

    slide, slide_index, action = get_target_slide(
        ctx.presentation,
        args.start_ppt_slide_index,
        next_search_index,
        args.overwrite_existing,
    )
    insert_picture_full_slide(ctx, slide, image_path)
    return InsertResult(slide_index=slide_index, action=action)


def get_foreground_window_handle() -> Optional[int]:
    try:
        import win32gui

        hwnd = int(win32gui.GetForegroundWindow())
        return hwnd or None
    except Exception:
        return None


def get_window_title(hwnd: Optional[int]) -> str:
    if not hwnd:
        return ""
    try:
        import win32gui

        return win32gui.GetWindowText(hwnd) or ""
    except Exception:
        return ""


def is_window_handle_valid(hwnd: int) -> bool:
    try:
        import win32gui

        return bool(win32gui.IsWindow(hwnd))
    except Exception:
        return False


def click_safe_google_point(monitor: MonitorInfo, args: argparse.Namespace) -> tuple[int, int]:
    x, y = monitor.point_from_ratio(args.focus_click_x_ratio, args.focus_click_y_ratio)
    pyautogui.click(x=x, y=y)
    return x, y


def focus_and_advance(
    google_slides_hwnd: int,
    monitor: MonitorInfo,
    args: argparse.Namespace,
    hotkeys: HotkeyController,
) -> FocusAdvanceResult:
    hwnd_focus_succeeded = False
    fallback_used: Optional[str] = None
    mouse_click_used = False
    click_coordinate: Optional[tuple[int, int]] = None
    advance_key_pressed: Optional[str] = None
    warning: Optional[str] = None

    hwnd_focus_succeeded, focus_detail = set_foreground_window(google_slides_hwnd)
    foreground_is_google_slides = hwnd_focus_succeeded

    if not hwnd_focus_succeeded and args.focus_mode == "alt-tab":
        fallback_used = "alt-tab"
        warning = "Alt+Tab fallback is less reliable and can switch to the wrong window."
        pyautogui.hotkey("alt", "tab")
        foreground_is_google_slides = get_foreground_window_handle() == google_slides_hwnd
        focus_detail = (
            f"{focus_detail}; Alt+Tab fallback sent; "
            f"foreground_is_stored_hwnd={foreground_is_google_slides}"
        )

    elif not hwnd_focus_succeeded and args.focus_mode == "click-safe":
        fallback_used = "click-safe"
        warning = (
            "Click-safe fallback can trigger videos, animations, or slide advancement. "
            "No advance key will be sent after the click to avoid a double advance."
        )
        click_coordinate = click_safe_google_point(monitor, args)
        mouse_click_used = True
        foreground_is_google_slides = get_foreground_window_handle() == google_slides_hwnd
        focus_detail = (
            f"{focus_detail}; click-safe fallback used at {click_coordinate}; "
            f"foreground_is_stored_hwnd={foreground_is_google_slides}"
        )
        sleep_with_abort(args.wait_after_focus, hotkeys)
        return FocusAdvanceResult(
            focus_mode=args.focus_mode,
            hwnd_focus_succeeded=False,
            foreground_is_google_slides=foreground_is_google_slides,
            focus_detail=focus_detail,
            fallback_used=fallback_used,
            mouse_click_used=mouse_click_used,
            click_coordinate=click_coordinate,
            advance_key_pressed=None,
            warning=warning,
        )

    elif not hwnd_focus_succeeded:
        warning = "HWND focus failed in default mode; advance key was not sent to avoid controlling the wrong window."
        return FocusAdvanceResult(
            focus_mode=args.focus_mode,
            hwnd_focus_succeeded=False,
            foreground_is_google_slides=False,
            focus_detail=focus_detail,
            fallback_used=None,
            mouse_click_used=False,
            click_coordinate=None,
            advance_key_pressed=None,
            warning=warning,
        )

    if sleep_with_abort(args.wait_after_focus, hotkeys):
        return FocusAdvanceResult(
            focus_mode=args.focus_mode,
            hwnd_focus_succeeded=hwnd_focus_succeeded,
            foreground_is_google_slides=foreground_is_google_slides,
            focus_detail=focus_detail,
            fallback_used=fallback_used,
            mouse_click_used=mouse_click_used,
            click_coordinate=click_coordinate,
            advance_key_pressed=None,
            warning="Abort requested before the advance key was sent.",
        )

    pyautogui.press(args.advance_key)
    advance_key_pressed = args.advance_key

    return FocusAdvanceResult(
        focus_mode=args.focus_mode,
        hwnd_focus_succeeded=hwnd_focus_succeeded,
        foreground_is_google_slides=foreground_is_google_slides,
        focus_detail=focus_detail,
        fallback_used=fallback_used,
        mouse_click_used=mouse_click_used,
        click_coordinate=click_coordinate,
        advance_key_pressed=advance_key_pressed,
        warning=warning,
    )


def sleep_with_abort(seconds: float, hotkeys: Optional[HotkeyController], step: float = 0.05) -> bool:
    deadline = time.monotonic() + max(0.0, seconds)
    while time.monotonic() < deadline:
        if hotkeys is not None and hotkeys.abort_requested():
            return True
        time.sleep(min(step, max(0.0, deadline - time.monotonic())))
    return bool(hotkeys is not None and hotkeys.abort_requested())


def wait_for_screen_stability(
    monitor: MonitorInfo,
    args: argparse.Namespace,
    hotkeys: HotkeyController,
) -> StabilizationResult:
    return screen_capture.wait_for_stability(
        monitor,
        stop_event=hotkeys.abort_event if hotkeys else None,
        enabled=not args.disable_stabilization,
        timeout=args.max_stabilization_wait,
        interval=args.stabilization_poll,
        threshold=args.stabilization_threshold,
    )


def post_advance_wait(
    monitor: MonitorInfo,
    args: argparse.Namespace,
    hotkeys: HotkeyController,
) -> StabilizationResult:
    if sleep_with_abort(args.wait_after_advance, hotkeys):
        return StabilizationResult(enabled=not args.disable_stabilization, triggered=False, waited_seconds=0.0, last_score=None, timed_out=False)
    return wait_for_screen_stability(monitor, args, hotkeys)


def maybe_save_at_end(ctx: Optional[PowerPointContext], args: argparse.Namespace) -> None:
    if args.dry_run or ctx is None:
        return
    if args.save_at_end:
        ctx.presentation.Save()
        log("PowerPoint presentation saved at end.")


def countdown(seconds: int, hotkeys: HotkeyController) -> bool:
    seconds = max(0, seconds)
    if seconds == 0:
        return not hotkeys.abort_requested()

    log(f"Starting in {seconds} seconds...")
    for remaining in range(seconds, 0, -1):
        if hotkeys.abort_requested():
            return False
        print(f"  {remaining}...", flush=True)
        if sleep_with_abort(1.0, hotkeys):
            return False
    return not hotkeys.abort_requested()


def format_hotkey_for_display(hotkey: str) -> str:
    return "+".join(part.strip().capitalize() for part in hotkey.split("+"))


def wait_for_start_signal(args: argparse.Namespace, hotkeys: HotkeyController) -> Optional[int]:
    if not hotkeys.start():
        raise RuntimeError(
            "Global hotkeys are unavailable. Run the terminal as administrator, "
            "or close software that blocks keyboard hooks."
        )

    print("Open Google Slides full-screen. Keep PowerPoint open in the background. Press Ctrl+Alt+S to start.")
    print(f"Press {format_hotkey_for_display(args.abort_hotkey)} to stop safely.")

    if not hotkeys.wait_for_start():
        return None

    google_slides_hwnd = hotkeys.start_hwnd
    if google_slides_hwnd is None:
        raise RuntimeError("Could not capture the foreground Google Slides window handle at start hotkey time.")
    if not is_window_handle_valid(google_slides_hwnd):
        raise RuntimeError(f"Captured HWND {google_slides_hwnd} is not a valid window.")

    log(f"Google Slides/browser HWND stored for refocus: {google_slides_hwnd}")
    if hotkeys.start_window_title:
        log(f"Stored window title: {hotkeys.start_window_title!r}")

    if not countdown(args.countdown, hotkeys):
        return None
    return google_slides_hwnd


def log_run_summary(args: argparse.Namespace, monitor: MonitorInfo) -> None:
    log(f"Capturing {args.max_slides} screens on monitor {monitor.index} from PowerPoint slide {args.start_ppt_slide_index}.")
    log(f"Focus: {args.focus_mode}. Slide delay: {args.wait_after_advance:g} s. Images: {args.temp_dir}.")
    if args.focus_mode == "alt-tab":
        log("Alt+Tab switches to the previous window. Check the window order before starting.")
    elif args.focus_mode == "click-safe":
        log("Clicking the slideshow can trigger an animation or advance a slide.")


def log_focus_advance_result(
    iteration: int,
    result: FocusAdvanceResult,
    args: argparse.Namespace,
    stabilization: StabilizationResult,
) -> None:
    actions = []
    if result.mouse_click_used:
        actions.append(f"click at {result.click_coordinate}")
    if result.advance_key_pressed:
        actions.append(f"key {result.advance_key_pressed!r}")
    action = ", ".join(actions) or "no input"
    waited = args.wait_after_advance + stabilization.waited_seconds
    log(f"Slide {iteration}: {result.focus_detail}. {action}. Waited {waited:.2f} s.")
    if stabilization.timed_out:
        log("The screen was still moving at the end of the wait.")
    if result.warning:
        log(result.warning)


def log_capture_insert_result(
    iteration: int,
    max_slides: int,
    screenshot_path: Path,
    insert_result: InsertResult,
    similarity_warning: bool,
) -> None:
    log(f"{iteration}/{max_slides}  {screenshot_path.name}  slide {insert_result.slide_index} ({insert_result.action})")
    if similarity_warning:
        log("This screen looks like the previous one.")


def run_capture_loop(
    monitor: MonitorInfo,
    ctx: Optional[PowerPointContext],
    args: argparse.Namespace,
    hotkeys: HotkeyController,
    google_slides_hwnd: int,
) -> str:
    args.temp_dir.mkdir(parents=True, exist_ok=True)

    previous_path: Optional[Path] = None
    next_search_index = args.start_ppt_slide_index

    for iteration in range(1, int(args.max_slides) + 1):
        if hotkeys.abort_requested():
            return "ESC pressed"

        if sleep_with_abort(args.wait_before_screenshot, hotkeys):
            return "ESC pressed"

        screenshot_path = capture_monitor_png(monitor, args.temp_dir, iteration)

        similarity_warning = False
        if previous_path is not None:
            score = image_difference_score(previous_path, screenshot_path)
            if score <= args.screen_change_threshold:
                similarity_warning = True

        insert_result = insert_or_log_dry_run(ctx, screenshot_path, next_search_index, args)
        next_search_index = insert_result.slide_index + 1
        log_capture_insert_result(iteration, int(args.max_slides), screenshot_path, insert_result, similarity_warning)
        previous_path = screenshot_path

        if iteration >= int(args.max_slides):
            return f"captured {args.max_slides} screens"

        if hotkeys.abort_requested():
            return "ESC pressed"

        focus_result = focus_and_advance(google_slides_hwnd, monitor, args, hotkeys)
        stabilization = post_advance_wait(monitor, args, hotkeys)
        log_focus_advance_result(iteration, focus_result, args, stabilization)

    return f"captured {args.max_slides} screens"


def main() -> int:
    pyautogui.FAILSAFE = True
    args = parse_args()

    try:
        validate_args(args)
        monitors = get_monitors()
        monitor = select_monitor(monitors, args.capture_monitor_index)
        resolve_max_slides(args)
        log_run_summary(args, monitor)

        ctx: Optional[PowerPointContext] = None
        if args.dry_run:
            log("DRY RUN enabled: screenshots will be captured, Google Slides will advance, PowerPoint will not be modified.")
        else:
            ctx = attach_powerpoint()
            prompt = (
                "This will insert screenshots into the active PowerPoint presentation "
                f"starting from slide {args.start_ppt_slide_index}. Continue? y/n"
            )
            if not ask_yes_no(prompt, default=False):
                log("Stopped before modifying PowerPoint.")
                return 0

        hotkeys = HotkeyController(args.start_hotkey, args.abort_hotkey)
        try:
            google_slides_hwnd = wait_for_start_signal(args, hotkeys)
            if google_slides_hwnd is None:
                log("Stopped before automation started.")
                return 0

            stop_reason = run_capture_loop(monitor, ctx, args, hotkeys, google_slides_hwnd)
            log(f"Stop reason: {stop_reason}.")
            maybe_save_at_end(ctx, args)
            return 0
        finally:
            hotkeys.stop()

    except KeyboardInterrupt:
        log("Stop reason: Ctrl+C pressed.")
        return 130
    except Exception as exc:
        log(f"Error: {exc}")
        if not args.dry_run:
            log("PowerPoint was not saved automatically unless --save-at-end had already completed.")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
