from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import numpy as np
from PIL import Image, ImageDraw

from capture_settings import Settings, load_settings, save_settings
from footer_detection import content_edge, detect_footer, render_preview
import capture_runner as runner
import screen_capture
from sample_slide import sample_slide


class FooterTests(unittest.TestCase):
    def test_cover_preserves_content_and_covers_entire_footer(self):
        with sample_slide(2560, 1440) as image:
            result = detect_footer(image)
            self.assertFalse(result.needs_review)
            self.assertIsNotNone(result.top)
            self.assertGreaterEqual(result.top, result.edge_bottom)
            self.assertLess(result.top, image.height * .93)
            before = np.asarray(image.convert("RGB"))
            after = np.asarray(render_preview(image, result))
            np.testing.assert_array_equal(before[:result.top], after[:result.top])
            self.assertTrue(np.all(after[result.top:] == 255))

    def test_empty_footer_needs_no_cover(self):
        with sample_slide(2560, 1440, footer=False) as image:
            result = detect_footer(image)
            self.assertFalse(result.needs_review)
            self.assertIsNone(result.top)

    def test_geometry_tracks_different_sizes_and_footer_heights(self):
        for width, height in ((800, 600), (1920, 1080), (2560, 1440)):
            for edge in (.86, .90, .94):
                with self.subTest(size=(width, height), edge=edge):
                    result = detect_footer(sample_slide(width, height, edge))
                    self.assertFalse(result.needs_review)
                    self.assertEqual(result.top, round(height * edge) + 2)

    def test_irregular_edge_preserved(self):
        image = sample_slide()
        ImageDraw.Draw(image).polygon([(80, 535), (120, 547), (170, 538)], fill=(227, 239, 244))
        result = detect_footer(image)
        self.assertFalse(result.needs_review)
        self.assertGreater(result.top, 547)

    def test_separator_line_without_panel(self):
        image = Image.new("RGB", (1000, 600), "white")
        draw = ImageDraw.Draw(image)
        draw.line((50, 540, 950, 540), fill="blue", width=2)
        draw.rectangle((60, 560, 180, 580), fill="blue")
        result = detect_footer(image)
        self.assertFalse(result.needs_review)
        self.assertGreater(result.top, 541)

    def test_unknown_layout_requests_review(self):
        result = detect_footer(Image.new("RGB", (1000, 600), "white"))
        self.assertTrue(result.needs_review)
        self.assertIsNone(result.top)

    def test_full_bleed_content_requests_review(self):
        result = detect_footer(Image.new("RGB", (1000, 600), "blue"))
        self.assertTrue(result.needs_review)

    def test_footer_with_center_content_requests_review(self):
        image = sample_slide()
        ImageDraw.Draw(image).rectangle((450, 558, 550, 580), fill="black")
        self.assertTrue(detect_footer(image).needs_review)

    def test_margin_cannot_slice_through_logo(self):
        self.assertTrue(detect_footer(sample_slide(), margin=25).needs_review)

    def test_manual_clamps_below_content(self):
        image = sample_slide()
        result = detect_footer(image, "Manual", 80)
        self.assertEqual(result.top, content_edge(image) + 2)
        self.assertFalse(result.needs_review)

    def test_off_and_manual_unknown_layout(self):
        image = Image.new("RGB", (1000, 600), "white")
        self.assertIsNone(detect_footer(image, "Off").top)
        self.assertEqual(detect_footer(image, "Manual", 93).top, 558)


class SettingsTests(unittest.TestCase):
    def test_roundtrip_and_corrupt_fallback(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "settings.json"
            settings = Settings(quantity=42, manual_top=93.5, wait_hotkey=True)
            save_settings(settings, path)
            self.assertEqual(load_settings(path), settings)
            path.write_text("invalid", encoding="utf-8")
            self.assertEqual(load_settings(path), Settings())

    def test_invalid_numbers_and_modes(self):
        for change in ({"quantity": 0}, {"delay": float("nan")}, {"manual_top": 100},
                       {"monitor": 0}, {"mode": "invalid"}, {"margin": -1}, {"quantity": True}):
            with self.subTest(change=change), self.assertRaises(ValueError):
                Settings(**change).validate()


class WorkerTests(unittest.TestCase):
    def run_worker(self, settings, stop_at=None, review=False, focus_error=False):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        folder = Path(temporary.name)
        events = []
        actions = []
        control = runner.RunControl()
        monitor = screen_capture.MonitorInfo(1, 0, 0, 1000, 600)
        context = SimpleNamespace(presentation=SimpleNamespace(Path="saved", Save=lambda: actions.append("save")))
        def emit(kind, value):
            events.append((kind, value))
            if kind == "progress" and value[0] == stop_at:
                control.stop.set()
        def capture(_monitor, directory, sequence):
            actions.append("capture")
            path = directory / f"slide_capture_{sequence:04d}.png"
            (Image.new("RGB", (1000, 600), "white") if review else sample_slide()).save(path)
            return path
        def focus(*_):
            actions.append("focus")
            if focus_error:
                raise RuntimeError("lost focus")
        with patch.object(runner, "DATA_DIR", folder), \
             patch.object(screen_capture, "get_monitors", return_value=[monitor, monitor, monitor]), \
             patch.object(runner, "connect_deck", return_value=context) as connect, \
             patch.object(runner, "validate_start_slide"), \
             patch.object(runner, "focus_source", side_effect=focus), \
             patch.object(runner, "verify_focus"), \
             patch.object(screen_capture, "wait_for_stability", return_value=SimpleNamespace(timed_out=False)), \
             patch.object(screen_capture, "capture_monitor_png", side_effect=capture), \
             patch.object(runner, "add_capture", side_effect=lambda _c, _p, t, _m, _f: actions.append("insert") or t), \
             patch.object(runner.RunControl, "wait", lambda self, _: self.check()), \
             patch("keyboard.add_hotkey", return_value="test"), \
             patch("keyboard.remove_hotkey"), \
             patch("pyautogui.press", side_effect=lambda _: actions.append("advance")):
            runner.run_capture(settings, "selected-deck", 123, control, emit)
            connected = connect.called
        done = next(value for kind, value in events if kind == "done")
        manifest = list(folder.glob("captures/*/run.json"))
        self.assertEqual(len(manifest), 1)
        report = json.loads(manifest[0].read_text(encoding="utf-8"))
        return actions, done, connected, report

    def test_three_captures_only_two_advances(self):
        actions, done, _, report = self.run_worker(Settings(quantity=3, countdown=0))
        self.assertEqual(done["status"], "complete")
        self.assertEqual(actions.count("insert"), 3)
        self.assertEqual(actions.count("advance"), 2)
        self.assertEqual([item["slide_index"] for item in report["captures"]], [3, 4, 5])
        self.assertEqual(actions[0:3], ["focus", "capture", "insert"])

    def test_stop_never_advances_after_progress_or_saves_partial_run(self):
        actions, done, _, _ = self.run_worker(Settings(quantity=3, countdown=0, save_at_end=True), stop_at=1)
        self.assertEqual(done["status"], "stopped")
        self.assertEqual(done["count"], 1)
        self.assertNotIn("advance", actions)
        self.assertNotIn("save", actions)

    def test_dry_run_never_connects_or_inserts(self):
        actions, done, connected, _ = self.run_worker(Settings(quantity=2, dry_run=True, countdown=0))
        self.assertFalse(connected)
        self.assertNotIn("insert", actions)
        self.assertEqual(done["count"], 2)

    def test_uncertain_footer_stops_before_insert_and_advance(self):
        actions, done, _, _ = self.run_worker(Settings(quantity=2, countdown=0), review=True)
        self.assertEqual(done["status"], "error")
        self.assertNotIn("insert", actions)
        self.assertNotIn("advance", actions)

    def test_focus_failure_prevents_capture(self):
        actions, done, _, _ = self.run_worker(Settings(quantity=2, countdown=0), focus_error=True)
        self.assertEqual(done["status"], "error")
        self.assertNotIn("capture", actions)

    def test_duplicate_prevents_second_insert(self):
        actions, done, _, _ = self.run_worker(Settings(quantity=3, countdown=0, stop_unchanged=True))
        self.assertEqual(done["status"], "error")
        self.assertEqual(actions.count("insert"), 1)
        self.assertIn("unchanged", done["error"])


if __name__ == "__main__":
    unittest.main()
