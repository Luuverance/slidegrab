from __future__ import annotations

import ctypes
from pathlib import Path
import queue
import sys
import threading
import tkinter as tk
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from PIL import ImageDraw, ImageTk
import win32com.client
import win32gui

import capture_runner as runner
import screen_capture
from capture_settings import Settings
from sample_slide import sample_slide


def main():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        pass
    app = win32com.client.Dispatch("PowerPoint.Application")
    before = [(str(p.FullName), int(p.Slides.Count), bool(p.Saved)) for p in app.Presentations]
    deck = app.Presentations.Add(False)
    root = tk.Tk()
    control = runner.RunControl()
    worker = None
    folder = Path(__file__).parent / "output" / "live"
    try:
        deck.PageSetup.SlideWidth = 960
        deck.PageSetup.SlideHeight = 540
        monitors = screen_capture.get_monitors()[1:]
        monitor = monitors[0]
        root.overrideredirect(True)
        root.geometry(f"{monitor.width}x{monitor.height}+0+0")
        root.title("SlideGrab test source")
        first = sample_slide(monitor.width, monitor.height, edge=0.92)
        second = first.copy()
        ImageDraw.Draw(second).rectangle((monitor.width * .3, monitor.height * .3,
                                          monitor.width * .7, monitor.height * .4), fill="#2450a0")
        photos = [ImageTk.PhotoImage(first), ImageTk.PhotoImage(second)]
        label = tk.Label(root, image=photos[0], borderwidth=0, highlightthickness=0)
        label.pack(fill="both", expand=True)
        root.update()
        hwnd = win32gui.GetAncestor(root.winfo_id(), 2)
        win32gui.SetWindowPos(hwnd, 0, monitor.left, monitor.top, monitor.width, monitor.height, 0x0010)
        root.update()
        presses = []
        def advance(_):
            presses.append(1)
            label.configure(image=photos[1])
        root.bind("<Right>", advance)
        root.focus_force()
        events = queue.Queue()
        modes = ["Single monitor"] + (["Dual monitor"] if len(monitors) > 1 else [])
        for mode in modes:
            presses.clear()
            label.configure(image=photos[0])
            root.update()
            settings = Settings(mode=mode, monitor=monitor.index, quantity=2, start_slide=1,
                                delay=.4, countdown=0, placement="Append to end")
            control = runner.RunControl()
            with patch.object(runner, "DATA_DIR", folder):
                worker = threading.Thread(target=runner.run_capture, args=(settings, str(deck.FullName), hwnd,
                                          control, lambda kind, value: events.put((kind, value))))
                worker.start()
                done = None
                def poll():
                    nonlocal done
                    try:
                        while True:
                            kind, value = events.get_nowait()
                            if kind == "done":
                                done = value
                                root.quit()
                    except queue.Empty:
                        pass
                    if done is None:
                        root.after(30, poll)
                timeout = root.after(20000, lambda: (control.stop.set(), root.quit()))
                poll()
                root.mainloop()
                root.after_cancel(timeout)
                worker.join(5)
                assert done is not None and done["status"] == "complete", done
                assert done["count"] == 2 and len(presses) == 1, (done, presses)
                print(f"PASS: {mode}: two live captures, one advance, two editable covers.")
        assert deck.Slides.Count == 2 * len(modes)
        for slide in deck.Slides:
            assert slide.Shapes.Count == 2
            assert slide.Shapes("AUTO_FOOTER_PATCH").Top > 490
        deck.Slides(2).Export(str((folder / "captured-second-slide.png").resolve()), "PNG", 1920, 1080)
    finally:
        control.stop.set()
        if worker:
            worker.join(5)
        root.destroy()
        deck.Saved = True
        deck.Close()
    after = [(str(p.FullName), int(p.Slides.Count), bool(p.Saved)) for p in app.Presentations]
    assert before == after
    print("PASS: existing PowerPoint decks unchanged.")


if __name__ == "__main__":
    main()
