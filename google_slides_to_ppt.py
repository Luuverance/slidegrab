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
    validate_start_slide,
)
from screen_capture import (
    MonitorInfo,
    StabilizationResult,
    capture_monitor_png,
    enumerate_window_candidates,
    get_monitors,
    image_difference_score,
)


START_PPT_SLIDE_INDEX = 3
CAPTURE_MONITOR_INDEX: Optional[int] = 1
MAX_SLIDES: Optional[int] = None

FOCUS_MODE = "window_handle"

ADVANCE_METHOD = "key"

ADVANCE_KEY = "right"
WAIT_AFTER_ADVANCE_SECONDS = 1.2
WAIT_BEFORE_SCREENSHOT_SECONDS = 0.2

GOOGLE_FOCUS_CLICK_X_RATIO = 0.05
GOOGLE_FOCUS_CLICK_Y_RATIO = 0.08
FOCUS_AFTER_WINDOW_SECONDS = 0.15
FOCUS_AFTER_CLICK_SECONDS = 0.15

USE_STABILIZATION_WAIT = True
STABILIZATION_POLL_SECONDS = 0.2
MAX_STABILIZATION_WAIT_SECONDS = 2.5
STABILIZATION_CHANGE_THRESHOLD = 0.8

STOP_IF_SCREEN_UNCHANGED = False
SCREEN_CHANGE_THRESHOLD = 1.2
UNCHANGED_ATTEMPTS_BEFORE_STOP = 2

START_HOTKEY = "ctrl+alt+s"
ABORT_HOTKEY = "esc"
START_COUNTDOWN_SECONDS = 3

TEMP_SCREENSHOT_DIR = Path(tempfile.gettempdir()) / "google_slides_to_powerpoint_screenshots"

OVERWRITE_EXISTING_AFTER_START = False
SAVE_AFTER_EACH_SLIDE = False
SAVE_AT_END = False
ASK_BEFORE_SAVE_AT_END = True
DRY_RUN = False
DRY_RUN_ADVANCE_TEST = False

FOCUS_TITLE_OR_PROCESS_KEYWORDS = (
    "Yandex",
    "Yandex Browser",
    "browser.exe",
    "Google Slides",
    "docs.google.com",
    "Presentation",
    "Chrome",
    "chrome.exe",
    "Edge",
    "msedge.exe",
)

VALID_FOCUS_MODES = ("window_handle", "safe_click_only", "click_then_key")
VALID_ADVANCE_METHODS = ("key", "click", "none")


@dataclass(frozen=True)
class FocusAdvanceResult:
    focus_mode: str
    focus_detail: str
    window_focused: bool
    mouse_click_used: bool
    click_coordinate: Optional[tuple[int, int]]
    advance_method_used: str
    key_pressed: Optional[str]
    warning: Optional[str] = None


class HotkeyController:
    def __init__(self, start_hotkey: str, abort_hotkey: str) -> None:
        self.start_hotkey = start_hotkey
        self.abort_hotkey = abort_hotkey
        self.start_event = threading.Event()
        self.abort_event = threading.Event()
        self._keyboard: Any = None
        self._hotkey_handles: list[Any] = []
        self.available = False

    def start(self) -> bool:
        try:
            import keyboard

            self._keyboard = keyboard
            self._hotkey_handles.append(keyboard.add_hotkey(self.start_hotkey, self.request_start))
            self._hotkey_handles.append(keyboard.add_hotkey(self.abort_hotkey, self.request_abort))
            self.available = True
            log(f"Start hotkey registered: {self.start_hotkey!r}")
            log(f"Abort hotkey registered: {self.abort_hotkey!r}")
            return True
        except Exception as exc:
            self.available = False
            log(
                f"Could not register global hotkeys ({self.start_hotkey!r}, {self.abort_hotkey!r}): {exc}. "
                "Run the terminal as administrator or use --start-now."
            )
            return False

    def request_start(self) -> None:
        self.start_event.set()
        log("Start hotkey pressed.")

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
        return True

    def stop(self) -> None:
        if self._keyboard is not None:
            for handle in self._hotkey_handles:
                try:
                    self._keyboard.remove_hotkey(handle)
                except Exception:
                    pass


def log(message: str) -> None:
    print(f"[{time.strftime('%H:%M:%S')}] {message}", flush=True)


def confirm(prompt: str, default: bool = False) -> bool:
    suffix = " [Y/n]: " if default else " [y/N]: "
    answer = input(prompt + suffix).strip().lower()
    if not answer:
        return default
    return answer in {"y", "yes"}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Capture Google Slides from one monitor into the active PowerPoint deck."
    )
    parser.add_argument("--dry-run", action="store_true", default=DRY_RUN)
    parser.add_argument("--dry-run-advance-test", action="store_true", default=DRY_RUN_ADVANCE_TEST)
    parser.add_argument("--monitor", "--capture-monitor-index", dest="monitor", type=int, default=CAPTURE_MONITOR_INDEX)
    parser.add_argument(
        "--start-slide",
        "--start-ppt-slide-index",
        dest="start_slide",
        type=int,
        default=START_PPT_SLIDE_INDEX,
    )
    parser.add_argument("--max-slides", type=int, default=MAX_SLIDES)
    parser.add_argument("--focus-mode", choices=VALID_FOCUS_MODES, default=FOCUS_MODE)
    parser.add_argument("--advance-method", choices=VALID_ADVANCE_METHODS, default=ADVANCE_METHOD)
    parser.add_argument("--advance-key", default=ADVANCE_KEY)
    parser.add_argument(
        "--wait",
        "--wait-after-advance",
        dest="wait_after_advance",
        type=float,
        default=WAIT_AFTER_ADVANCE_SECONDS,
    )
    parser.add_argument("--wait-before-screenshot", type=float, default=WAIT_BEFORE_SCREENSHOT_SECONDS)
    parser.add_argument("--threshold", type=float, default=SCREEN_CHANGE_THRESHOLD)
    parser.add_argument("--temp-dir", type=Path, default=TEMP_SCREENSHOT_DIR)
    parser.add_argument("--start-hotkey", default=START_HOTKEY)
    parser.add_argument("--abort-hotkey", default=ABORT_HOTKEY)
    parser.add_argument("--countdown", type=int, default=START_COUNTDOWN_SECONDS)
    parser.add_argument("--start-now", action="store_true", help="Skip the start hotkey and begin after countdown.")
    parser.add_argument("--focus-click-x-ratio", type=float, default=GOOGLE_FOCUS_CLICK_X_RATIO)
    parser.add_argument("--focus-click-y-ratio", type=float, default=GOOGLE_FOCUS_CLICK_Y_RATIO)
    parser.add_argument("--disable-stabilization-wait", action="store_true")
    parser.add_argument("--stabilization-threshold", type=float, default=STABILIZATION_CHANGE_THRESHOLD)
    parser.add_argument("--stabilization-poll", type=float, default=STABILIZATION_POLL_SECONDS)
    parser.add_argument("--max-stabilization-wait", type=float, default=MAX_STABILIZATION_WAIT_SECONDS)
    parser.add_argument(
        "--overwrite-existing-after-start",
        action="store_true",
        default=OVERWRITE_EXISTING_AFTER_START,
        help="Clear and reuse nonblank slides at/after the start index.",
    )
    parser.add_argument("--save-after-each-slide", action="store_true", default=SAVE_AFTER_EACH_SLIDE)
    parser.add_argument("--save-at-end", action="store_true", default=SAVE_AT_END)
    parser.add_argument("--no-save-prompt", action="store_true")
    parser.add_argument(
        "--stop-if-screen-unchanged",
        dest="stop_if_screen_unchanged",
        action="store_true",
        default=STOP_IF_SCREEN_UNCHANGED,
        help="Stop if the capture monitor appears unchanged after advancing twice.",
    )
    parser.add_argument(
        "--no-stop-if-screen-unchanged",
        dest="stop_if_screen_unchanged",
        action="store_false",
        help="Keep inserting captures even when screenshots look similar.",
    )
    return parser.parse_args()


def print_monitors(monitors: Iterable[MonitorInfo]) -> None:
    log("Detected monitors. Index 0 is the virtual desktop; use a physical monitor index if possible.")
    for monitor in monitors:
        label = "virtual desktop" if monitor.index == 0 else "physical monitor"
        print(
            f"  {monitor.index}: {label}, "
            f"left={monitor.left}, top={monitor.top}, "
            f"width={monitor.width}, height={monitor.height}"
        )


def choose_monitor(
    monitors: list[MonitorInfo],
    configured_index: Optional[int],
    focus_click_x_ratio: float,
    focus_click_y_ratio: float,
) -> MonitorInfo:
    print_monitors(monitors)
    by_index = {monitor.index: monitor for monitor in monitors}

    if configured_index in by_index and configured_index != 0:
        prompt = f"Capture monitor [{configured_index}]? Press Enter to accept, or type another index: "
    else:
        prompt = "Type the physical monitor index that contains Google Slides full-screen: "

    while True:
        raw = input(prompt).strip()
        if not raw and configured_index in by_index and configured_index != 0:
            selected = by_index[configured_index]
            break
        try:
            selected_index = int(raw)
        except ValueError:
            print("Please type a monitor number, for example 1 or 2.")
            continue
        if selected_index == 0:
            print("Index 0 captures the combined virtual desktop. Choose a physical monitor if you can.")
        if selected_index in by_index:
            selected = by_index[selected_index]
            break
        print(f"Monitor {selected_index} was not detected.")

    click_x, click_y = selected.point_from_ratio(focus_click_x_ratio, focus_click_y_ratio)
    log(
        f"Selected monitor {selected.index}: "
        f"left={selected.left}, top={selected.top}, width={selected.width}, height={selected.height}"
    )
    log(f"Safe fallback click point on this monitor: x={click_x}, y={click_y}")
    return selected


def resolve_max_slides(args: argparse.Namespace) -> int:
    if args.max_slides is not None:
        if args.max_slides < 1:
            raise ValueError("--max-slides must be 1 or greater.")
        return args.max_slides

    prompt = "How many advance steps should be tested? " if args.dry_run_advance_test else (
        "MAX_SLIDES is not set. How many Google Slides screens should be captured? "
    )
    while True:
        raw = input(prompt).strip()
        try:
            value = int(raw)
        except ValueError:
            print("Please type a whole number, for example 25.")
            continue
        if value >= 1:
            args.max_slides = value
            return value
        print("Please type 1 or greater.")


def get_target_slide(
    presentation: Any,
    start_index: int,
    next_search_index: int,
    overwrite_existing_after_start: bool,
) -> tuple[Any, int, str]:
    validate_start_slide(presentation, start_index)
    next_search_index = max(start_index, next_search_index)
    slide_count = int(presentation.Slides.Count)

    if overwrite_existing_after_start:
        while int(presentation.Slides.Count) < next_search_index:
            add_blank_slide_at_end(presentation)
        slide = presentation.Slides(next_search_index)
        if is_slide_blank(slide):
            action = "reused existing blank slide"
        else:
            clear_slide(slide)
            action = "cleared and reused existing slide"
        return slide, int(slide.SlideIndex), action

    if next_search_index <= slide_count:
        for slide_index in range(next_search_index, slide_count + 1):
            slide = presentation.Slides(slide_index)
            if is_slide_blank(slide):
                return slide, int(slide.SlideIndex), "reused existing blank slide"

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
            f"{image_path.name} at/after PowerPoint slide {next_search_index}; "
            "PowerPoint was not modified."
        )
        return InsertResult(slide_index=next_search_index, action=action)

    if ctx is None:
        raise RuntimeError("PowerPoint context is missing.")

    slide, slide_index, action = get_target_slide(
        ctx.presentation,
        args.start_slide,
        next_search_index,
        args.overwrite_existing_after_start,
    )
    insert_picture_full_slide(ctx, slide, image_path)

    if args.save_after_each_slide:
        ctx.presentation.Save()
        log("PowerPoint presentation saved after this slide.")

    return InsertResult(slide_index=slide_index, action=action)


def set_foreground_window(hwnd: int) -> bool:
    focused, _ = screen_capture.set_foreground_window(hwnd)
    return focused


def focus_google_slides_by_window_handle(monitor: MonitorInfo) -> tuple[bool, str]:
    candidates = enumerate_window_candidates(monitor, FOCUS_TITLE_OR_PROCESS_KEYWORDS)
    if not candidates:
        return False, "no matching Yandex/Google Slides/browser window found on selected monitor"

    best = candidates[0]
    if set_foreground_window(best.hwnd):
        time.sleep(FOCUS_AFTER_WINDOW_SECONDS)
        return (
            True,
            f"focused hwnd={best.hwnd}, title={best.title!r}, process={best.process_name!r}, "
            f"overlap={best.overlap_area}",
        )

    return (
        False,
        f"found hwnd={best.hwnd}, title={best.title!r}, process={best.process_name!r}, "
        "but SetForegroundWindow failed",
    )


def click_safe_google_point(monitor: MonitorInfo, args: argparse.Namespace) -> tuple[int, int]:
    x, y = monitor.point_from_ratio(args.focus_click_x_ratio, args.focus_click_y_ratio)
    pyautogui.click(x=x, y=y)
    time.sleep(FOCUS_AFTER_CLICK_SECONDS)
    return x, y


def perform_focus_and_advance(monitor: MonitorInfo, args: argparse.Namespace) -> FocusAdvanceResult:
    click_coordinate: Optional[tuple[int, int]] = None
    mouse_click_used = False
    window_focused = False
    key_pressed: Optional[str] = None
    warning: Optional[str] = None

    if args.focus_mode == "safe_click_only":
        click_coordinate = click_safe_google_point(monitor, args)
        return FocusAdvanceResult(
            focus_mode=args.focus_mode,
            focus_detail="safe click used as the advance action; no key was sent",
            window_focused=False,
            mouse_click_used=True,
            click_coordinate=click_coordinate,
            advance_method_used="click",
            key_pressed=None,
        )

    if args.focus_mode == "click_then_key":
        click_coordinate = click_safe_google_point(monitor, args)
        pyautogui.press(args.advance_key)
        warning = "FOCUS_MODE='click_then_key' can skip slides because it performs a click and a keypress."
        return FocusAdvanceResult(
            focus_mode=args.focus_mode,
            focus_detail="clicked first, then sent key",
            window_focused=False,
            mouse_click_used=True,
            click_coordinate=click_coordinate,
            advance_method_used="click_then_key",
            key_pressed=args.advance_key,
            warning=warning,
        )

    window_focused, focus_detail = focus_google_slides_by_window_handle(monitor)
    if not window_focused and args.advance_method == "key":
        click_coordinate = click_safe_google_point(monitor, args)
        warning = (
            "Window-handle focus failed, so a fallback safe click was used and the keypress was skipped "
            "to avoid a double-advance."
        )
        return FocusAdvanceResult(
            focus_mode=args.focus_mode,
            focus_detail=f"{focus_detail}; fallback safe click treated as the advance action",
            window_focused=False,
            mouse_click_used=True,
            click_coordinate=click_coordinate,
            advance_method_used="fallback_click_no_key",
            key_pressed=None,
            warning=warning,
        )

    if args.advance_method == "key":
        pyautogui.press(args.advance_key)
        key_pressed = args.advance_key
        advance_method_used = "key"
    elif args.advance_method == "click":
        click_coordinate = click_safe_google_point(monitor, args)
        mouse_click_used = True
        advance_method_used = "click"
    else:
        advance_method_used = "none"

    return FocusAdvanceResult(
        focus_mode=args.focus_mode,
        focus_detail=focus_detail,
        window_focused=window_focused,
        mouse_click_used=mouse_click_used,
        click_coordinate=click_coordinate,
        advance_method_used=advance_method_used,
        key_pressed=key_pressed,
        warning=warning,
    )


def wait_for_screen_stability(
    monitor: MonitorInfo,
    args: argparse.Namespace,
    hotkeys: Optional[HotkeyController],
) -> StabilizationResult:
    return screen_capture.wait_for_stability(
        monitor,
        stop_event=hotkeys.abort_event if hotkeys else None,
        enabled=not args.disable_stabilization_wait,
        timeout=args.max_stabilization_wait,
        interval=args.stabilization_poll,
        threshold=args.stabilization_threshold,
    )


def maybe_save_at_end(ctx: Optional[PowerPointContext], args: argparse.Namespace) -> None:
    if args.dry_run or args.dry_run_advance_test or ctx is None:
        return

    if args.save_at_end:
        ctx.presentation.Save()
        log("PowerPoint presentation saved at end.")
        return

    if not args.no_save_prompt and ASK_BEFORE_SAVE_AT_END:
        if confirm("Save the PowerPoint presentation now?", default=False):
            ctx.presentation.Save()
            log("PowerPoint presentation saved.")
        else:
            log("PowerPoint presentation was not saved by this script.")


def countdown(seconds: int) -> None:
    seconds = max(0, seconds)
    if seconds == 0:
        return
    log(f"Starting in {seconds} seconds...")
    for remaining in range(seconds, 0, -1):
        print(f"  {remaining}...", flush=True)
        time.sleep(1)


def format_hotkey_for_display(hotkey: str) -> str:
    return "+".join(part.strip().capitalize() for part in hotkey.split("+"))


def wait_for_start_signal(args: argparse.Namespace, hotkeys: HotkeyController) -> bool:
    if args.start_now:
        log("--start-now enabled; skipping start hotkey.")
        countdown(args.countdown)
        return True

    if not hotkeys.start():
        if confirm("Global hotkeys are unavailable. Begin countdown-start mode now?", default=False):
            countdown(args.countdown)
            return True
        return False

    print(
        "Arrange Google Slides full-screen on the capture monitor and PowerPoint on the other monitor, "
        f"then press {format_hotkey_for_display(args.start_hotkey)} to start."
    )
    print(f"Press {format_hotkey_for_display(args.abort_hotkey)} to abort.")
    if not hotkeys.wait_for_start():
        return False
    countdown(args.countdown)
    return not hotkeys.abort_requested()


def post_advance_wait(
    monitor: MonitorInfo,
    args: argparse.Namespace,
    hotkeys: Optional[HotkeyController],
) -> StabilizationResult:
    if args.wait_after_advance > 0:
        time.sleep(args.wait_after_advance)
    return wait_for_screen_stability(monitor, args, hotkeys)


def log_advance_result(
    iteration_label: str,
    result: FocusAdvanceResult,
    args: argparse.Namespace,
    stabilization: StabilizationResult,
) -> None:
    actions = []
    if result.mouse_click_used:
        actions.append(f"click at {result.click_coordinate}")
    if result.key_pressed:
        actions.append(f"key {result.key_pressed!r}")
    action = ", ".join(actions) or "no input"
    waited = args.wait_after_advance + stabilization.waited_seconds
    log(f"{iteration_label}: {result.focus_detail}. {action}. Waited {waited:.2f} s.")
    if stabilization.timed_out:
        log("The screen was still moving at the end of the wait.")
    if result.warning:
        log(result.warning)


def log_iteration_summary(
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
) -> str:
    args.temp_dir.mkdir(parents=True, exist_ok=True)

    previous_path: Optional[Path] = None
    next_search_index = args.start_slide
    unchanged_attempts = 0

    for iteration in range(1, args.max_slides + 1):
        if hotkeys.abort_requested():
            return "user pressed abort hotkey"

        if args.wait_before_screenshot > 0:
            time.sleep(args.wait_before_screenshot)

        screenshot_path = capture_monitor_png(monitor, args.temp_dir, iteration)

        similarity_warning = False
        if previous_path is not None:
            score = image_difference_score(previous_path, screenshot_path)
            if score <= args.threshold:
                similarity_warning = True
                if args.stop_if_screen_unchanged:
                    unchanged_attempts += 1
                    log(
                        "Screen appears unchanged after advancing; "
                        f"attempt {unchanged_attempts}/{UNCHANGED_ATTEMPTS_BEFORE_STOP}."
                    )
                    if unchanged_attempts >= UNCHANGED_ATTEMPTS_BEFORE_STOP:
                        return "screen unchanged after two advances"
            else:
                unchanged_attempts = 0

        insert_result = insert_or_log_dry_run(ctx, screenshot_path, next_search_index, args)
        next_search_index = insert_result.slide_index + 1
        log_iteration_summary(iteration, args.max_slides, screenshot_path, insert_result, similarity_warning)
        previous_path = screenshot_path

        if iteration >= args.max_slides:
            return f"captured {args.max_slides} screens"

        if hotkeys.abort_requested():
            return "user pressed abort hotkey"

        advance_result = perform_focus_and_advance(monitor, args)
        stabilization = post_advance_wait(monitor, args, hotkeys)
        log_advance_result(f"Iteration {iteration}", advance_result, args, stabilization)

    return f"captured {args.max_slides} screens"


def run_dry_run_advance_test(
    monitor: MonitorInfo,
    args: argparse.Namespace,
    hotkeys: HotkeyController,
) -> str:
    log("DRY_RUN_ADVANCE_TEST enabled: PowerPoint will not be modified and screenshots will not be captured.")
    for iteration in range(1, args.max_slides + 1):
        if hotkeys.abort_requested():
            return "user pressed abort hotkey"
        advance_result = perform_focus_and_advance(monitor, args)
        stabilization = post_advance_wait(monitor, args, hotkeys)
        log_advance_result(f"Advance test {iteration}/{args.max_slides}", advance_result, args, stabilization)
    return f"advance test completed ({args.max_slides} step(s))"


def print_run_summary(args: argparse.Namespace, monitor: MonitorInfo) -> None:
    log(f"Capturing {args.max_slides} screens on monitor {monitor.index} from PowerPoint slide {args.start_slide}.")
    log(f"Focus: {args.focus_mode}. Slide delay: {args.wait_after_advance:g} s. Images: {args.temp_dir}.")
    if args.focus_mode == "click_then_key":
        log("A click followed by a keypress can advance two slides.")


def main() -> int:
    pyautogui.FAILSAFE = True
    args = parse_args()

    try:
        monitors = get_monitors()
        monitor = choose_monitor(monitors, args.monitor, args.focus_click_x_ratio, args.focus_click_y_ratio)
        resolve_max_slides(args)
        print_run_summary(args, monitor)

        ctx: Optional[PowerPointContext] = None
        if args.dry_run_advance_test:
            log("PowerPoint will not be touched in DRY_RUN_ADVANCE_TEST mode.")
        elif args.dry_run:
            log("DRY RUN enabled: screenshots will be captured, but PowerPoint will not be modified.")
        else:
            ctx = attach_powerpoint()
            validate_start_slide(ctx.presentation, args.start_slide)
            if not confirm(f"This will start inserting screenshots from slide {args.start_slide}. Continue?", default=False):
                log("Stopped before modifying PowerPoint.")
                return 0

        hotkeys = HotkeyController(args.start_hotkey, args.abort_hotkey)
        try:
            if not wait_for_start_signal(args, hotkeys):
                log("Stopped before automation started.")
                return 0

            if args.dry_run_advance_test:
                stop_reason = run_dry_run_advance_test(monitor, args, hotkeys)
            else:
                stop_reason = run_capture_loop(monitor, ctx, args, hotkeys)
            log(f"Stopped: {stop_reason}.")
            maybe_save_at_end(ctx, args)
            return 0
        finally:
            hotkeys.stop()
    except KeyboardInterrupt:
        log("Stopped: Ctrl+C pressed.")
        return 130
    except Exception as exc:
        log(f"Error: {exc}")
        log("PowerPoint was not saved automatically after the error unless a prior save option was enabled.")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
