from __future__ import annotations

from dataclasses import dataclass

import cv2
import numpy as np
from PIL import Image, ImageDraw


@dataclass(frozen=True)
class FooterResult:
    top: int | None
    edge_bottom: int | None
    needs_review: bool
    message: str


def content_edge(image: Image.Image) -> int | None:
    rgb = np.asarray(image.convert("RGB"))
    height, width = rgb.shape[:2]
    y0 = int(height * 0.65)
    ink = (rgb[y0:].min(axis=2) < 247).astype(np.uint8)
    count, _, stats, _ = cv2.connectedComponentsWithStats(ink, connectivity=8)
    bottoms = []
    for index in range(1, count):
        x, y, w, h, area = stats[index]
        if w >= width * 0.40 and area >= width * 0.20:
            bottom = y0 + int(y + h)
            if bottom >= height * 0.72:
                bottoms.append(bottom)
    return max(bottoms) if bottoms else None


def detect_footer(image: Image.Image, mode: str = "Automatic", manual_top: float = 92.0,
                  margin: int = 2) -> FooterResult:
    if mode not in ("Automatic", "Manual", "Off"):
        raise ValueError("Unknown footer mode.")
    if mode == "Off":
        return FooterResult(None, None, False, "Footer cover is off.")
    if not 70 <= manual_top <= 99.5 or not 0 <= margin <= 30:
        raise ValueError("Invalid footer position or margin.")
    rgb = np.asarray(image.convert("RGB"))
    height, width = rgb.shape[:2]
    edge = content_edge(image)
    if mode == "Manual":
        top = round(height * manual_top / 100)
        requested = top
        if edge is not None:
            top = max(top, edge + margin)
        if top >= height:
            return FooterResult(None, edge, True, "Content reaches the bottom; no safe space for a cover.")
        note = " Moved below the detected content edge." if top != requested else ""
        return FooterResult(top, edge, False, f"Manual cover starts at {top / height:.2%}.{note}")
    if edge is None:
        return FooterResult(None, None, True, "No clear content edge found. Use Manual and check the preview.")
    if edge > height * 0.97:
        return FooterResult(None, edge, True, "Content extends into the footer. Check the image in Manual mode.")
    white = rgb.min(axis=2) >= 247
    row_white = white.mean(axis=1)
    gap = max(2, round(height * 0.002))
    top = None
    for y in range(edge, min(height - gap, edge + max(6, round(height * 0.02)))):
        if np.all(row_white[y:y + gap] >= 0.998):
            top = y + margin
            break
    if top is None or top >= height:
        return FooterResult(None, edge, True, "No white gap below the content edge; automatic cover paused.")
    if top > edge and not np.all(row_white[edge:top] >= 0.998):
        return FooterResult(None, edge, True, "The safety gap would cut through footer text. Reduce the gap or use Manual.")
    region = white[top:]
    center = region[:, int(width * 0.30):int(width * 0.70)]
    if region.mean() < 0.84 or center.mean() < 0.995:
        return FooterResult(None, edge, True, "The area below the edge is not a clear white footer. Use Manual.")
    ink_pixels = int(np.count_nonzero(~region))
    if ink_pixels < max(10, width * height * 0.00001):
        return FooterResult(None, edge, False, "Footer is already clear; no cover needed.")
    return FooterResult(top, edge, False, f"White cover starts at {top / height:.2%}; content edge preserved.")


def render_preview(image: Image.Image, result: FooterResult) -> Image.Image:
    preview = image.convert("RGB").copy()
    if result.top is not None:
        ImageDraw.Draw(preview).rectangle((0, result.top, preview.width, preview.height), fill="white")
    return preview
