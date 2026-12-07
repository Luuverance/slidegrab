# SlideGrab

SlideGrab takes screenshots of a browser slideshow and puts each one on its own PowerPoint slide. It works with one or two monitors.

## Install and run

You'll need Windows, Python 3.10 or newer with Tk, and desktop PowerPoint. In PowerShell, run

```powershell
git clone https://github.com/Luuverance/slidegrab.git
cd slidegrab
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe screenshot_studio.py
```

Prefer double-clicking? Run `setup.cmd` once, then open `start.vbs` whenever you need it.

## Grab some slides

1. Open your destination deck in PowerPoint. In your browser, go full-screen on the first slide you want to capture.
2. Pick the monitor, browser window and deck. Set how many screens to grab. Choose **Append to end** if you're starting with an empty deck.
3. Click **Preview monitor** to check the framing. **Automatic** can cover a white footer with an editable rectangle. Choose **Off** to keep the whole screenshot as it is.
4. Click **Start capture**. Press **Ctrl+Alt+X** to stop early. Save your deck in PowerPoint when you're done.

**Test capture** saves just the images. **Captures folder** opens the originals.

To capture from the terminal, run

```powershell
.\.venv\Scripts\python.exe google_slides_to_ppt.py --max-slides 10 --start-slide 1
```

For a single monitor, use `google_slides_to_ppt_single_monitor.py` with the same flags. Both scripts accept `--help`.
