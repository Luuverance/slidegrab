import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from screenshot_studio import ScreenshotStudio
from capture_settings import Settings
from sample_slide import sample_slide


def check_layout(sample):
    with patch("screenshot_studio.load_settings", return_value=Settings()):
        app = ScreenshotStudio()
    try:
        app.update()
        app.load_image(sample)
        app.update()
        assert app.last_result.top is not None
        for size in ("1180x850", "1040x760"):
            app.geometry(size)
            app.update()
            bounds = []
            def check(parent):
                for child in parent.winfo_children():
                    if child.winfo_ismapped():
                        left = child.winfo_rootx() - app.winfo_rootx()
                        top = child.winfo_rooty() - app.winfo_rooty()
                        right = left + child.winfo_width()
                        bottom = top + child.winfo_height()
                        if left < 0 or top < 0 or right > app.winfo_width() + 2 or bottom > app.winfo_height() + 2:
                            bounds.append((str(child), left, top, right, bottom))
                    check(child)
            check(app)
            assert not bounds, (size, bounds)
            assert app.canvas.winfo_height() >= 150, (size, app.canvas.winfo_height())
        app.vars["footer"].set("Manual")
        app.vars["manual_top"].set("80")
        app.update()
        assert app.last_result.top >= app.last_result.edge_bottom
        app.vars["placement"].set("Append to end")
        assert str(app.start_spin.cget("state")) == "disabled"
        app._set_busy(True)
        assert str(app.start_button.cget("state")) == "disabled"
        assert str(app.stop_button.cget("state")) == "normal"
        app._set_busy(False)
        assert str(app.start_button.cget("state")) == "normal"
        assert str(app.start_spin.cget("state")) == "disabled"
        app.vars["quantity"].set("bad")
        try:
            app.read_settings()
            raise AssertionError("Invalid quantity accepted")
        except ValueError:
            pass
        print("PASS: default/minimum window bounds, preview, manual guard, append control, busy/stop controls, invalid input.")
    finally:
        app.destroy()


def main():
    with TemporaryDirectory() as folder:
        sample = Path(folder) / "slide.png"
        sample_slide().save(sample)
        check_layout(sample)


if __name__ == "__main__":
    main()
