from __future__ import annotations


import argparse
import sys
import time
from dataclasses import dataclass
from typing import Any, Optional


PATCH_NAME = "AUTO_FOOTER_PATCH"
DEFAULT_START_SLIDE = 1
DEFAULT_SKIP_EXISTING = True
DEFAULT_REPLACE_EXISTING = False
DEFAULT_PATCH_MODE = "solid-white-rectangle"
DEFAULT_FILL_COLOR = "FFFFFF"

MsoTrue = -1
MsoFalse = 0
MsoShapeRectangle = 1
MsoBringToFront = 0

VALID_PATCH_MODES = ("solid-white-rectangle", "clone-selected-shape")


@dataclass(frozen=True)
class PatchTemplate:
    source_slide_index: Optional[int]
    shape_name: str
    left: float
    top: float
    width: float
    height: float
    rotation: float


@dataclass
class PatchSummary:
    scanned: int = 0
    inserted: int = 0
    skipped: int = 0
    replaced: int = 0
    errors: int = 0


def log(message: str) -> None:
    print(f"[{time.strftime('%H:%M:%S')}] {message}", flush=True)


def confirm(prompt: str, default: bool = False) -> bool:
    suffix = " [Y/n]: " if default else " [y/N]: "
    answer = input(prompt + suffix).strip().lower()
    if not answer:
        return default
    return answer in {"y", "yes"}


def safe_get(obj: Any, attr: str, default: Any = None) -> Any:
    try:
        return getattr(obj, attr)
    except Exception:
        return default


def parse_fill_color(value: str) -> int:
    cleaned = value.strip().removeprefix("#").removeprefix("0x").removeprefix("0X")
    if len(cleaned) != 6:
        raise argparse.ArgumentTypeError("--fill-color must be a 6-digit hex color such as FFFFFF.")
    try:
        return int(cleaned, 16)
    except ValueError as exc:
        raise argparse.ArgumentTypeError("--fill-color must be a 6-digit hex color such as FFFFFF.") from exc


def normalize_fill_color(value: str) -> str:
    return value.strip().removeprefix("#").removeprefix("0x").removeprefix("0X").upper()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Apply a visible footer-cover patch to PowerPoint slides using COM automation."
    )
    parser.add_argument("--start-slide", type=int, default=DEFAULT_START_SLIDE)
    parser.add_argument("--end-slide", type=int, default=None)
    parser.add_argument(
        "--source-slide",
        type=int,
        default=None,
        help="Slide containing the selected template shape. Used to avoid modifying it unless requested.",
    )
    parser.add_argument("--replace-existing", action="store_true", default=DEFAULT_REPLACE_EXISTING)
    parser.add_argument(
        "--skip-existing",
        action=argparse.BooleanOptionalAction,
        default=DEFAULT_SKIP_EXISTING,
        help="Skip slides that already contain --patch-name. Enabled by default.",
    )
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--patch-name", default=PATCH_NAME)
    parser.add_argument("--patch-mode", choices=VALID_PATCH_MODES, default=DEFAULT_PATCH_MODE)
    parser.add_argument("--fill-color", default=DEFAULT_FILL_COLOR, help="Hex fill color. Default: FFFFFF.")
    parser.add_argument("--save", action="store_true")
    args = parser.parse_args()
    args.fill_color = normalize_fill_color(args.fill_color)
    try:
        args.fill_rgb = parse_fill_color(args.fill_color)
    except argparse.ArgumentTypeError as exc:
        parser.error(str(exc))
    return args


def get_powerpoint_app() -> Any:
    try:
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("pywin32 is not installed. Run: pip install pywin32") from exc

    try:
        return win32com.client.GetActiveObject("PowerPoint.Application")
    except Exception as exc:
        raise RuntimeError("No running PowerPoint instance was detected.") from exc


def get_active_presentation(app: Any) -> Any:
    try:
        if int(app.Presentations.Count) == 0:
            raise RuntimeError("PowerPoint is open, but no presentation is open.")
        return app.ActivePresentation
    except Exception as exc:
        if isinstance(exc, RuntimeError):
            raise
        raise RuntimeError("Could not access the active PowerPoint presentation.") from exc


def get_selected_shape(app: Any) -> Any:
    try:
        selection = app.ActiveWindow.Selection
        shape_range = selection.ShapeRange
        count = int(shape_range.Count)
    except Exception as exc:
        raise RuntimeError("Please select the footer patch shape in PowerPoint before running this script.") from exc

    if count < 1:
        raise RuntimeError("Please select the footer patch shape in PowerPoint before running this script.")
    if count > 1:
        log(f"Warning: {count} shapes are selected. The first selected shape will be used as the template.")

    return shape_range(1)


def get_shape_parent_slide_index(shape: Any) -> Optional[int]:
    try:
        return int(shape.Parent.SlideIndex)
    except Exception:
        return None


def read_patch_template(shape: Any, source_slide_override: Optional[int]) -> PatchTemplate:
    return PatchTemplate(
        source_slide_index=source_slide_override or get_shape_parent_slide_index(shape),
        shape_name=str(safe_get(shape, "Name", "")),
        left=float(safe_get(shape, "Left", 0.0)),
        top=float(safe_get(shape, "Top", 0.0)),
        width=float(safe_get(shape, "Width", 0.0)),
        height=float(safe_get(shape, "Height", 0.0)),
        rotation=float(safe_get(shape, "Rotation", 0.0)),
    )


def get_slide_count(presentation: Any) -> int:
    return int(presentation.Slides.Count)


def validate_slide_range(start_slide: int, end_slide: int, slide_count: int) -> None:
    if start_slide < 1:
        raise ValueError("--start-slide must be 1 or greater.")
    if end_slide < start_slide:
        raise ValueError("--end-slide must be greater than or equal to --start-slide.")
    if end_slide > slide_count:
        raise ValueError(f"--end-slide is {end_slide}, but the active presentation has only {slide_count} slides.")


def iter_patch_shapes(slide: Any, patch_name: str) -> list[Any]:
    matches: list[Any] = []
    for index in range(1, int(slide.Shapes.Count) + 1):
        shape = slide.Shapes(index)
        if str(safe_get(shape, "Name", "")) == patch_name:
            matches.append(shape)
    return matches


def slide_has_patch(slide: Any, patch_name: str) -> bool:
    return bool(iter_patch_shapes(slide, patch_name))


def remove_existing_patch(slide: Any, patch_name: str) -> int:
    matches = iter_patch_shapes(slide, patch_name)
    for shape in reversed(matches):
        shape.Delete()
    return len(matches)


def create_solid_rectangle_patch(slide: Any, template: PatchTemplate, patch_name: str, fill_rgb: int) -> Any:
    shape = slide.Shapes.AddShape(
        MsoShapeRectangle,
        template.left,
        template.top,
        template.width,
        template.height,
    )
    shape.Name = patch_name
    shape.Left = template.left
    shape.Top = template.top
    shape.Width = template.width
    shape.Height = template.height
    shape.Rotation = template.rotation

    shape.Fill.Visible = MsoTrue
    shape.Fill.Solid()
    shape.Fill.ForeColor.RGB = fill_rgb
    shape.Fill.Transparency = 0.0

    shape.Line.Visible = MsoFalse
    shape.ZOrder(MsoBringToFront)
    return shape


def clone_selected_shape_to_slide(slide: Any, selected_shape: Any, template: PatchTemplate, patch_name: str) -> Any:
    selected_shape.Copy()
    pasted_range = slide.Shapes.Paste()
    shape = pasted_range(1)
    shape.Name = patch_name
    shape.Left = template.left
    shape.Top = template.top
    shape.Width = template.width
    shape.Height = template.height
    shape.Rotation = template.rotation
    shape.ZOrder(MsoBringToFront)
    return shape


def copy_patch_to_slide(
    slide: Any,
    selected_shape: Any,
    template: PatchTemplate,
    args: argparse.Namespace,
) -> Any:
    if args.patch_mode == "clone-selected-shape":
        return clone_selected_shape_to_slide(slide, selected_shape, template, args.patch_name)
    return create_solid_rectangle_patch(slide, template, args.patch_name, args.fill_rgb)


def verify_inserted_patch(shape: Any, template: PatchTemplate) -> list[str]:
    warnings: list[str] = []
    fill_visible = safe_get(safe_get(shape, "Fill"), "Visible")
    fill_transparency = safe_get(safe_get(shape, "Fill"), "Transparency")
    line_visible = safe_get(safe_get(shape, "Line"), "Visible")
    width = float(safe_get(shape, "Width", 0.0))
    height = float(safe_get(shape, "Height", 0.0))

    if fill_visible != MsoTrue:
        warnings.append(f"Fill.Visible is {fill_visible}, expected {MsoTrue}.")
    if fill_transparency is None:
        warnings.append("Fill.Transparency could not be read.")
    elif abs(float(fill_transparency) - 0.0) > 0.001:
        warnings.append(f"Fill.Transparency is {fill_transparency}, expected 0.0.")
    if line_visible != MsoFalse:
        warnings.append(f"Line.Visible is {line_visible}, expected {MsoFalse}.")
    if abs(width - template.width) > 0.01 or abs(height - template.height) > 0.01:
        warnings.append(
            f"Size is width={width:.2f}, height={height:.2f}; "
            f"expected width={template.width:.2f}, height={template.height:.2f}."
        )
    return warnings


def should_skip_source_slide(slide_index: int, template: PatchTemplate, args: argparse.Namespace) -> bool:
    if template.source_slide_index != slide_index:
        return False
    return not args.replace_existing


def action_for_slide(slide: Any, slide_index: int, template: PatchTemplate, args: argparse.Namespace) -> tuple[str, int]:
    if should_skip_source_slide(slide_index, template, args):
        return "skip_source", 0

    existing_count = len(iter_patch_shapes(slide, args.patch_name))
    if existing_count > 0 and args.replace_existing:
        return "replace", existing_count
    if existing_count > 0 and args.skip_existing:
        return "skip_existing", existing_count
    if existing_count > 0:
        return "insert_additional", existing_count
    return "insert", 0


def log_slide_action(slide_index: int, action: str, args: argparse.Namespace, template: PatchTemplate) -> None:
    log(
        f"Slide {slide_index}: {action}; patch={args.patch_name!r}; "
        f"left={template.left:.2f}, top={template.top:.2f}, "
        f"width={template.width:.2f}, height={template.height:.2f}"
    )


def apply_patch_to_range(
    presentation: Any,
    selected_shape: Any,
    template: PatchTemplate,
    args: argparse.Namespace,
) -> PatchSummary:
    summary = PatchSummary()
    for slide_index in range(args.start_slide, args.end_slide + 1):
        summary.scanned += 1
        try:
            slide = presentation.Slides(slide_index)
            action, existing_count = action_for_slide(slide, slide_index, template, args)

            if action == "skip_source":
                summary.skipped += 1
                log_slide_action(slide_index, "skipped source slide/template patch", args, template)
                continue
            if action == "skip_existing":
                summary.skipped += 1
                log_slide_action(slide_index, f"skipped existing patch ({existing_count} found)", args, template)
                continue

            if args.dry_run:
                dry_action = {
                    "replace": f"DRY RUN would replace ({existing_count} old patch shape(s))",
                    "insert_additional": f"DRY RUN would insert additional patch ({existing_count} already found)",
                    "insert": "DRY RUN would insert",
                }[action]
                log_slide_action(slide_index, dry_action, args, template)
                if action == "replace":
                    summary.replaced += 1
                else:
                    summary.inserted += 1
                continue

            if action == "replace":
                remove_existing_patch(slide, args.patch_name)
                shape = copy_patch_to_slide(slide, selected_shape, template, args)
                summary.replaced += 1
                log_slide_action(slide_index, f"replaced ({existing_count} old patch shape(s) removed)", args, template)
            else:
                shape = copy_patch_to_slide(slide, selected_shape, template, args)
                summary.inserted += 1
                if action == "insert_additional":
                    log_slide_action(slide_index, f"inserted additional patch ({existing_count} already found)", args, template)
                else:
                    log_slide_action(slide_index, "inserted", args, template)

            for warning in verify_inserted_patch(shape, template):
                log(f"Slide {slide_index}: warning: {warning}")
        except Exception as exc:
            summary.errors += 1
            log(f"Slide {slide_index}: error: {exc}")
    return summary


def print_template_details(template: PatchTemplate, args: argparse.Namespace) -> None:
    log("Selected template geometry:")
    print(f"  Source slide: {template.source_slide_index}")
    print(f"  Template shape name: {template.shape_name!r}")
    print(f"  Left: {template.left:.2f}")
    print(f"  Top: {template.top:.2f}")
    print(f"  Width: {template.width:.2f}")
    print(f"  Height: {template.height:.2f}")
    print(f"  Rotation: {template.rotation:.2f}")
    print(f"  Patch mode: {args.patch_mode}")
    print(f"  Fill color: {args.fill_color}")
    print("  Transparency: 0.0")
    print("  Outline: disabled")
    if args.patch_mode == "clone-selected-shape":
        print("  WARNING: clone-selected-shape may fail with pictures, transparency, or unusual pasted objects.")


def print_summary(summary: PatchSummary) -> None:
    log("Summary:")
    print(f"  total slides scanned: {summary.scanned}")
    print(f"  inserted count: {summary.inserted}")
    print(f"  skipped count: {summary.skipped}")
    print(f"  replaced count: {summary.replaced}")
    print(f"  errors count: {summary.errors}")


def main() -> int:
    args = parse_args()

    try:
        if args.replace_existing and args.skip_existing:
            log("Warning: --replace-existing overrides --skip-existing for slides that already contain the patch.")

        app = get_powerpoint_app()
        presentation = get_active_presentation(app)
        slide_count = get_slide_count(presentation)
        if args.end_slide is None:
            args.end_slide = slide_count
        validate_slide_range(args.start_slide, args.end_slide, slide_count)

        selected_shape = get_selected_shape(app)
        template = read_patch_template(selected_shape, args.source_slide)

        log(f"Active presentation: {presentation.Name}")
        log(f"Patch name for inserted shapes: {args.patch_name!r}")
        print_template_details(template, args)

        if not args.dry_run:
            prompt = (
                f"This will apply the selected patch to slides {args.start_slide} through {args.end_slide} "
                "in the active PowerPoint presentation. Continue?"
            )
            if not confirm(prompt, default=False):
                log("Stopped before modifying PowerPoint.")
                return 0
        else:
            log("DRY RUN enabled: PowerPoint will not be modified.")

        summary = apply_patch_to_range(presentation, selected_shape, template, args)
        print_summary(summary)

        if args.save and not args.dry_run:
            presentation.Save()
            log("PowerPoint presentation saved.")
        elif args.save and args.dry_run:
            log("--save ignored because --dry-run is enabled.")
        else:
            log("PowerPoint presentation was not saved by this script.")
        return 0 if summary.errors == 0 else 1
    except RuntimeError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"Unexpected error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
