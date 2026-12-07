from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import win32com.client
from PIL import Image
import numpy as np

from capture_runner import add_capture
from footer_detection import detect_footer, render_preview
from powerpoint import PowerPointContext
from sample_slide import sample_slide


def main():
    folder = Path(__file__).parent / "output"
    folder.mkdir(exist_ok=True)
    app = win32com.client.Dispatch("PowerPoint.Application")
    before = [(str(p.FullName), int(p.Slides.Count), bool(p.Saved)) for p in app.Presentations]
    deck = app.Presentations.Add(False)
    reopened = None
    try:
        deck.PageSetup.SlideWidth = 960
        deck.PageSetup.SlideHeight = 540
        sentinel = deck.Slides.Add(1, 12)
        sentinel.Shapes.AddTextbox(1, 30, 30, 400, 60).TextFrame.TextRange.Text = "PRESERVE EXISTING CONTENT"
        sentinel_id = int(sentinel.SlideID)
        ctx = PowerPointContext(app, deck, 960, 540)
        path = (folder / "slide.png").resolve()
        with sample_slide(2560, 1440) as image:
            image.save(path)
            result = detect_footer(image)
            render_preview(image, result).save(folder / "expected.png")
        index = add_capture(ctx, path, 1, "Insert new slides", result)
        assert index == 1 and int(deck.Slides.Count) == 2
        assert int(deck.Slides(2).SlideID) == sentinel_id
        assert deck.Slides(2).Shapes(1).TextFrame.TextRange.Text == "PRESERVE EXISTING CONTENT"
        screenshot = deck.Slides(1)
        assert screenshot.Shapes.Count == 2
        cover = screenshot.Shapes("AUTO_FOOTER_PATCH")
        assert abs(float(cover.Top) - 540 * result.top / 1440) < .01
        assert int(cover.Fill.ForeColor.RGB) == 16777215 and int(cover.Line.Visible) == 0
        exported = (folder / "powerpoint-result.png").resolve()
        screenshot.Export(str(exported), "PNG", 2560, 1440)
        with Image.open(exported) as image, Image.open(path) as original:
            array = np.asarray(image.convert("RGB"))
            reference = np.asarray(original.convert("RGB"))
            assert np.mean(np.abs(array[:result.edge_bottom].astype(float) - reference[:result.edge_bottom])) < 1.0
            assert np.all(array[result.top + 2:] >= 254)
        deck.Slides.Add(3, 12)
        assert add_capture(ctx, path, 2, "Reuse empty slides", result) == 3
        assert int(deck.Slides(2).SlideID) == sentinel_id
        assert add_capture(ctx, path, 999, "Append to end", result) == 4
        output_deck = (folder / "integration-check.pptx").resolve()
        deck.SaveAs(str(output_deck), 24)
        deck.Close()
        deck = None
        reopened = app.Presentations.Open(str(output_deck), True, False, False)
        assert reopened.Slides.Count == 4
        assert reopened.Slides(1).Shapes("AUTO_FOOTER_PATCH").Fill.ForeColor.RGB == 16777215
        print(f"PASS: insert/reuse/append, editable cover, save/reopen, pixel comparison. Output: {exported}")
    finally:
        if reopened is not None:
            reopened.Close()
        if deck is not None:
            deck.Saved = True
            deck.Close()
    after = [(str(p.FullName), int(p.Slides.Count), bool(p.Saved)) for p in app.Presentations]
    assert before == after, (before, after)
    print("PASS: existing deck names, slide counts, and saved flags unchanged.")


if __name__ == "__main__":
    main()
