from __future__ import annotations

import json
import threading
import time
import uuid
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Callable

from PIL import Image

import screen_capture
from apply_footer_patch import PATCH_NAME, PatchTemplate, create_solid_rectangle_patch
from capture_settings import DATA_DIR, Settings
from footer_detection import FooterResult, detect_footer, render_preview
from powerpoint import PP_LAYOUT_BLANK, PowerPointContext, insert_picture_full_slide, validate_start_slide


class Stopped(Exception):
    pass


class RunControl:
    def __init__(self) -> None:
        self.stop = threading.Event()
        self.begin = threading.Event()

    def check(self) -> None:
        if self.stop.is_set():
            raise Stopped()

    def wait(self, seconds: float) -> None:
        if self.stop.wait(max(0, seconds)):
            raise Stopped()


@dataclass(frozen=True)
class Deck:
    name: str
    full_name: str
    slides: int
    active: bool


def list_decks() -> list[Deck]:
    import win32com.client
    app = win32com.client.GetActiveObject("PowerPoint.Application")
    active = str(app.ActivePresentation.FullName) if app.Presentations.Count else ""
    return [Deck(str(p.Name), str(p.FullName), int(p.Slides.Count), str(p.FullName) == active)
            for p in app.Presentations]


def connect_deck(full_name: str) -> PowerPointContext:
    import win32com.client
    app = win32com.client.GetActiveObject("PowerPoint.Application")
    for presentation in app.Presentations:
        if str(presentation.FullName) == full_name:
            if bool(presentation.ReadOnly):
                raise RuntimeError("The selected PowerPoint deck is read-only.")
            setup = presentation.PageSetup
            return PowerPointContext(app, presentation, float(setup.SlideWidth), float(setup.SlideHeight))
    raise RuntimeError("The selected deck is no longer open. Refresh PowerPoint and select it again.")


def source_windows(monitor: screen_capture.MonitorInfo) -> list[screen_capture.WindowCandidate]:
    browsers = {"chrome.exe", "browser.exe", "msedge.exe", "firefox.exe", "brave.exe", "opera.exe"}
    candidates = screen_capture.enumerate_window_candidates(monitor, browsers)
    return [item for item in candidates if item.process_name.lower() in browsers]


def focus_source(hwnd: int, monitor) -> None:
    import win32gui
    ok, detail = screen_capture.set_foreground_window(hwnd)
    if not ok:
        raise RuntimeError(f"Could not focus the source window. {detail}")
    rect = win32gui.GetWindowRect(hwnd)
    if screen_capture.overlap_area(rect, monitor.rect) < monitor.width * monitor.height * 0.90:
        raise RuntimeError("Put the source presentation full-screen on the selected capture monitor.")
    if win32gui.GetForegroundWindow() != hwnd:
        raise RuntimeError("The source lost focus. Stopped to avoid capturing or advancing another window.")


def verify_focus(hwnd: int) -> None:
    import win32gui
    if win32gui.GetForegroundWindow() != hwnd:
        raise RuntimeError("The source lost focus. Return to the source presentation and start again.")


def add_capture(ctx: PowerPointContext, image_path: Path, target: int, placement: str, footer: FooterResult) -> int:
    presentation = ctx.presentation
    created = False
    if placement == "Reuse empty slides":
        slide = None
        for index in range(target, int(presentation.Slides.Count) + 1):
            candidate = presentation.Slides(index)
            if int(candidate.Shapes.Count) == 0:
                slide = candidate
                break
        if slide is None:
            slide = presentation.Slides.Add(int(presentation.Slides.Count) + 1, PP_LAYOUT_BLANK)
            created = True
    else:
        index = int(presentation.Slides.Count) + 1 if placement == "Append to end" else target
        slide = presentation.Slides.Add(index, PP_LAYOUT_BLANK)
        created = True
    try:
        picture = insert_picture_full_slide(ctx, slide, image_path)
        picture.Name = "SCREENSHOT_STUDIO_CAPTURE"
        if footer.top is not None:
            with Image.open(image_path) as image:
                top = ctx.slide_height * footer.top / image.height
            template = PatchTemplate(None, PATCH_NAME, 0, top, ctx.slide_width, ctx.slide_height - top, 0)
            create_solid_rectangle_patch(slide, template, PATCH_NAME, 0xFFFFFF)
        return int(slide.SlideIndex)
    except Exception:
        try:
            if created:
                slide.Delete()
            else:
                while slide.Shapes.Count:
                    slide.Shapes(1).Delete()
        except Exception:
            pass
        raise


def run_capture(settings: Settings, deck_name: str, hwnd: int, control: RunControl,
                emit: Callable[[str, object], None]) -> None:
    import keyboard
    import pythoncom
    import pyautogui

    pythoncom.CoInitialize()
    ctx = None
    handles = []
    completed = 0
    status = "error"
    error = ""
    folder = DATA_DIR / "captures" / (time.strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:6])
    records = []
    try:
        settings.validate()
        monitors = screen_capture.get_monitors()[1:]
        monitor = next((m for m in monitors if m.index == settings.monitor), None)
        if monitor is None:
            raise RuntimeError("The selected monitor is no longer connected.")
        if settings.mode == "Dual monitor" and len(monitors) < 2:
            raise RuntimeError("Only one monitor was detected. Choose Single monitor.")
        if not settings.dry_run:
            ctx = connect_deck(deck_name)
            if settings.placement != "Append to end":
                validate_start_slide(ctx.presentation, settings.start_slide)
            if settings.save_at_end and not str(ctx.presentation.Path):
                raise RuntimeError("Save this deck in PowerPoint once before enabling Save at end.")
        folder.mkdir(parents=True, exist_ok=True)
        emit("folder", str(folder))
        try:
            handles.append(keyboard.add_hotkey("ctrl+alt+x", control.stop.set, suppress=True))
            if settings.wait_hotkey:
                handles.append(keyboard.add_hotkey("ctrl+alt+s", control.begin.set, suppress=True))
        except Exception as exc:
            if settings.wait_hotkey:
                raise RuntimeError("Start hotkey unavailable. Turn off Wait for Ctrl+Alt+S.") from exc
            emit("log", "Global Stop hotkey unavailable; use the Stop button or move the mouse to a screen corner.")
        if settings.wait_hotkey:
            emit("status", "Ready — focus your first source slide, then press Ctrl+Alt+S.")
            while not control.begin.wait(0.1):
                control.check()
        for remaining in range(settings.countdown, 0, -1):
            emit("status", f"Starting in {remaining}…  Ctrl+Alt+X stops capture.")
            control.wait(1)
        pyautogui.FAILSAFE = True
        target = settings.start_slide
        previous = None
        for sequence in range(1, settings.quantity + 1):
            control.check()
            focus_source(hwnd, monitor)
            control.wait(0.3 if settings.mode == "Single monitor" else 0.2)
            stability = screen_capture.wait_for_stability(monitor, stop_event=control.stop)
            control.check()
            if stability.timed_out:
                raise RuntimeError("The source is still moving. Wait for animations or increase the slide delay.")
            verify_focus(hwnd)
            path = screen_capture.capture_monitor_png(monitor, folder, sequence)
            control.check()
            if previous is not None and screen_capture.image_difference_score(previous, path) <= 1.2:
                if settings.stop_unchanged:
                    raise RuntimeError(f"Capture {sequence} looks unchanged. Stopped before inserting a duplicate; image saved for review.")
                emit("log", f"Capture {sequence} looks similar to the previous one; continuing.")
            with Image.open(path) as image:
                footer = detect_footer(image, settings.footer, settings.manual_top, settings.margin)
                if settings.dry_run and not footer.needs_review:
                    render_preview(image, footer).save(folder / f"preview_{sequence:04d}.png")
            emit("preview", (str(path), footer))
            if footer.needs_review:
                raise RuntimeError(f"Capture {sequence}: {footer.message} This capture was not inserted. Source is still on this slide.")
            control.check()
            index = add_capture(ctx, path, target, settings.placement, footer) if ctx else None
            completed += 1
            records.append({"capture": path.name, "slide_index": index, "footer": asdict(footer)})
            if index is not None:
                target = index + 1
            emit("progress", (completed, settings.quantity))
            emit("log", f"{completed}/{settings.quantity} — " + (f"PowerPoint slide {index}. " if index else "Test capture. ") + footer.message)
            previous = path
            if sequence < settings.quantity:
                control.check()
                focus_source(hwnd, monitor)
                control.wait(0.15)
                verify_focus(hwnd)
                control.check()
                pyautogui.press(settings.advance_key)
                control.wait(settings.delay)
        control.check()
        if ctx and settings.save_at_end:
            ctx.presentation.Save()
            emit("log", "PowerPoint saved.")
        status = "complete"
    except Stopped:
        status = "stopped"
    except Exception as exc:
        error = str(exc)
        emit("log", f"Stopped: {error}")
    finally:
        for handle in handles:
            try:
                keyboard.remove_hotkey(handle)
            except Exception:
                pass
        try:
            if folder.exists():
                (folder / "run.json").write_text(json.dumps({"settings": asdict(settings), "deck": deck_name,
                    "status": status, "error": error, "captures": records}, indent=2), encoding="utf-8")
        except OSError as exc:
            emit("log", f"Could not write run report: {exc}")
        ctx = None
        pythoncom.CoUninitialize()
        emit("done", {"status": status, "count": completed, "error": error, "folder": str(folder),
                      "saved": status == "complete" and settings.save_at_end and not settings.dry_run,
                      "dry_run": settings.dry_run})
