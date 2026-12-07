from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any


PP_LAYOUT_BLANK = 12
MSO_PLACEHOLDER = 14


@dataclass
class PowerPointContext:
    app: Any
    presentation: Any
    slide_width: float
    slide_height: float


@dataclass(frozen=True)
class InsertResult:
    slide_index: int
    action: str


def attach_powerpoint() -> PowerPointContext:
    try:
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("pywin32 is not installed. Run: pip install pywin32") from exc

    try:
        app = win32com.client.GetActiveObject("PowerPoint.Application")
    except Exception as exc:
        raise RuntimeError("No running PowerPoint instance was detected. Open desktop PowerPoint first.") from exc

    try:
        if int(app.Presentations.Count) == 0:
            raise RuntimeError("PowerPoint is open, but no presentation is open.")
        presentation = app.ActivePresentation
    except RuntimeError:
        raise
    except Exception as exc:
        raise RuntimeError("Could not access the active PowerPoint presentation.") from exc

    slide_width = float(presentation.PageSetup.SlideWidth)
    slide_height = float(presentation.PageSetup.SlideHeight)
    print(f"Using {presentation.Name} ({slide_width:g} x {slide_height:g} pt)")
    return PowerPointContext(app, presentation, slide_width, slide_height)


def validate_start_slide(presentation: Any, start_index: int) -> None:
    if start_index < 1:
        raise ValueError("START_PPT_SLIDE_INDEX must be 1 or greater.")
    existing_count = int(presentation.Slides.Count)
    if existing_count < start_index - 1:
        raise RuntimeError(
            f"The active presentation has {existing_count} slide(s), but insertion is configured "
            f"to start at slide {start_index}. Add the preserved slide(s) first or lower --start-slide."
        )


def shape_has_visible_content(shape: Any) -> bool:
    try:
        if int(shape.Visible) == 0:
            return False
    except Exception:
        pass

    try:
        shape_type = int(shape.Type)
    except Exception:
        shape_type = None

    try:
        has_text_frame = bool(shape.HasTextFrame)
        has_text = bool(shape.TextFrame.HasText) if has_text_frame else False
        text = shape.TextFrame.TextRange.Text.strip() if has_text else ""
    except Exception:
        has_text_frame = False
        text = ""

    if shape_type == MSO_PLACEHOLDER:
        return bool(text)

    if has_text_frame:
        return bool(text)

    return True


def is_slide_blank(slide: Any) -> bool:
    try:
        shape_count = int(slide.Shapes.Count)
    except Exception:
        return False

    if shape_count == 0:
        return True

    for shape_index in range(1, shape_count + 1):
        if shape_has_visible_content(slide.Shapes(shape_index)):
            return False
    return True


def clear_slide(slide: Any) -> None:
    for shape_index in range(int(slide.Shapes.Count), 0, -1):
        slide.Shapes(shape_index).Delete()


def add_blank_slide_at_end(presentation: Any) -> Any:
    new_index = int(presentation.Slides.Count) + 1
    return presentation.Slides.Add(new_index, PP_LAYOUT_BLANK)


def insert_picture_full_slide(ctx: PowerPointContext, slide: Any, image_path: Path) -> Any:
    return slide.Shapes.AddPicture(str(image_path.resolve()), False, True, 0, 0, ctx.slide_width, ctx.slide_height)
