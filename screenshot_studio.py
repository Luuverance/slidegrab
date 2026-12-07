from __future__ import annotations

import argparse
import ctypes
import os
import queue
import sys
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from PIL import Image, ImageTk

from capture_settings import DATA_DIR, Settings, load_settings, save_settings
import capture_runner as runner
import screen_capture
from footer_detection import detect_footer, render_preview
from powerpoint import validate_start_slide


BG = "#f2f5fa"
INK = "#142b49"
MUTED = "#5c7089"
ACCENT = "#2464dc"


class ScreenshotStudio(tk.Tk):
    def __init__(self, sample: str | None = None):
        super().__init__()
        self.title("SlideGrab")
        self.geometry("1180x850")
        self.minsize(1040, 760)
        self.configure(bg=BG)
        self.events = queue.Queue()
        self.control = None
        self.busy = False
        self.closing = False
        self.last_folder = None
        self.original = None
        self.photo = self.detail_photo = None
        self.preview_bounds = None
        self.last_result = None
        self.preview_error = None
        self.disabled = []
        self.monitors = []
        self.sources = []
        self.decks = []
        self.settings = load_settings()
        self.vars = {}
        for key, value in vars(self.settings).items():
            cls = tk.BooleanVar if isinstance(value, bool) else tk.StringVar
            self.vars[key] = cls(self, value=value)
        self.monitor_text = tk.StringVar()
        self.source_text = tk.StringVar()
        self.deck_text = tk.StringVar()
        self.status = tk.StringVar(value="Choose a source and an open PowerPoint deck to begin.")
        self.footer_status = tk.StringVar(value="Preview a slide to check the footer cover before capturing.")
        self.show_original = tk.BooleanVar(value=False)
        self._style()
        self._build()
        self.refresh()
        self.after(100, self._poll)
        self.protocol("WM_DELETE_WINDOW", self.close)
        for key in ("footer", "manual_top", "margin"):
            self.vars[key].trace_add("write", lambda *_: self._redraw())
        self.vars["placement"].trace_add("write", lambda *_: self._placement_changed())
        self._placement_changed()
        if sample:
            self.after(200, lambda: self.load_image(sample))

    def _style(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(".", font=("Segoe UI", 10), foreground=INK, background=BG)
        style.configure("TFrame", background=BG)
        style.configure("Card.TFrame", background="white")
        style.configure("Card.TLabel", background="white")
        style.configure("Muted.TLabel", background="white", foreground=MUTED, font=("Segoe UI", 9))
        style.configure("Section.TLabel", background="white", font=("Segoe UI Semibold", 12))
        style.configure("Title.TLabel", font=("Segoe UI Semibold", 23), background=BG)
        style.configure("TButton", padding=(12, 8), background="#e7edf6", borderwidth=0)
        style.map("TButton", background=[("active", "#dce6f5")])
        style.configure("Primary.TButton", background=ACCENT, foreground="white", font=("Segoe UI Semibold", 11))
        style.map("Primary.TButton", background=[("disabled", "#becbe1"), ("active", "#1b52ba")])
        style.configure("TCombobox", fieldbackground="white", padding=5)
        style.map("TCombobox", fieldbackground=[("readonly", "white"), ("disabled", "#edf0f5")])
        style.configure("TSpinbox", fieldbackground="white", padding=5)
        style.configure("TCheckbutton", background="white", padding=(0, 3))
        style.configure("TNotebook", background="white", borderwidth=0)
        style.configure("TNotebook.Tab", padding=(15, 8))
        style.configure("Horizontal.TProgressbar", background=ACCENT, troughcolor="#e0e7f1", borderwidth=0)

    def _label(self, parent, text, row, column=0):
        ttk.Label(parent, text=text, style="Card.TLabel").grid(row=row, column=column, sticky="w", pady=(9, 3))

    def _combo(self, parent, key, values, row, column=0, width=24):
        widget = ttk.Combobox(parent, textvariable=self.vars[key], values=values, state="readonly", width=width)
        widget.grid(row=row, column=column, sticky="ew", padx=(0, 8) if column == 0 else 0)
        return widget

    def _spin(self, parent, key, row, column, low, high, increment=1):
        widget = ttk.Spinbox(parent, textvariable=self.vars[key], from_=low, to=high, increment=increment, width=9)
        widget.grid(row=row, column=column, sticky="ew", padx=(0, 10) if column == 0 else 0)
        return widget

    def _build(self):
        head = ttk.Frame(self, padding=(24, 18, 24, 12))
        head.pack(fill="x")
        ttk.Label(head, text="SlideGrab", style="Title.TLabel").pack(side="left")
        body = ttk.Frame(self, padding=(24, 0, 24, 0))
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, minsize=370, weight=0)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)
        left = ttk.Frame(body, style="Card.TFrame", padding=18)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        left.columnconfigure(0, weight=1)
        heading = ttk.Frame(left, style="Card.TFrame")
        heading.grid(row=0, column=0, sticky="ew")
        ttk.Label(heading, text="Capture setup", style="Section.TLabel").pack(side="left")
        ttk.Button(heading, text="Refresh", command=self.refresh).pack(side="right")
        self._label(left, "Screen arrangement", 1)
        self._combo(left, "mode", ("Dual monitor", "Single monitor"), 2)
        self._label(left, "Capture monitor", 3)
        self.monitor_box = ttk.Combobox(left, textvariable=self.monitor_text, state="readonly", width=36)
        self.monitor_box.grid(row=4, column=0, sticky="ew")
        self.monitor_box.bind("<<ComboboxSelected>>", self._monitor_changed)
        self._label(left, "Source browser window", 5)
        self.source_box = ttk.Combobox(left, textvariable=self.source_text, state="readonly", width=36)
        self.source_box.grid(row=6, column=0, sticky="ew")
        self._label(left, "Target PowerPoint deck", 7)
        self.deck_box = ttk.Combobox(left, textvariable=self.deck_text, state="readonly", width=36)
        self.deck_box.grid(row=8, column=0, sticky="ew")
        self.deck_note = ttk.Label(left, text="", style="Muted.TLabel", wraplength=335)
        self.deck_note.grid(row=9, column=0, sticky="w", pady=(4, 1))
        self.deck_box.bind("<<ComboboxSelected>>", lambda _: self._deck_note())
        small = ttk.Frame(left, style="Card.TFrame")
        small.grid(row=10, column=0, sticky="ew")
        small.columnconfigure((0, 1), weight=1)
        self._label(small, "Screens to capture", 0, 0)
        self._label(small, "Start at PPT slide", 0, 1)
        self._spin(small, "quantity", 1, 0, 1, 10000)
        self.start_spin = self._spin(small, "start_slide", 1, 1, 1, 100000)
        self._label(small, "Slide delay (sec)", 2, 0)
        self._label(small, "Next slide key", 2, 1)
        self._spin(small, "delay", 3, 0, .2, 60, .2)
        self._combo(small, "advance_key", ("right", "pagedown", "space"), 3, 1, 10)
        self._label(left, "Where to put captures", 11)
        self._combo(left, "placement", ("Insert new slides", "Append to end", "Reuse empty slides"), 12)
        options = ttk.Frame(left, style="Card.TFrame", padding=(0, 12, 0, 0))
        options.grid(row=13, column=0, sticky="ew")
        for key, label in (
            ("wait_hotkey", "Wait for Ctrl+Alt+S before starting"),
            ("dry_run", "Test capture — save images only"),
            ("save_at_end", "Save PowerPoint when complete"),
            ("stop_unchanged", "Stop before inserting an unchanged screen"),
        ):
            ttk.Checkbutton(options, text=label, variable=self.vars[key]).pack(anchor="w")
        timing = ttk.Frame(left, style="Card.TFrame")
        timing.grid(row=14, column=0, sticky="w", pady=(8, 0))
        ttk.Label(timing, text="Start countdown", style="Card.TLabel").pack(side="left")
        ttk.Spinbox(timing, textvariable=self.vars["countdown"], from_=0, to=60, width=4).pack(side="left", padx=10)
        ttk.Label(timing, text="seconds", style="Muted.TLabel").pack(side="left")
        right = ttk.Frame(body, style="Card.TFrame", padding=18)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(2, weight=1)
        ttk.Label(right, text="Footer cover", style="Section.TLabel").grid(row=0, column=0, sticky="w")
        footer_controls = ttk.Frame(right, style="Card.TFrame")
        footer_controls.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        footer_controls.columnconfigure(0, weight=1)
        self._label(footer_controls, "Placement", 0, 0)
        self._label(footer_controls, "Manual top %", 0, 1)
        self._label(footer_controls, "Gap (pixels)", 0, 2)
        self._combo(footer_controls, "footer", ("Automatic", "Manual", "Off"), 1, 0, 15)
        self.manual_spin = self._spin(footer_controls, "manual_top", 1, 1, 70, 99.5, .1)
        self._spin(footer_controls, "margin", 1, 2, 0, 30)
        tabs = ttk.Notebook(right)
        tabs.grid(row=2, column=0, sticky="nsew")
        preview = ttk.Frame(tabs, style="Card.TFrame", padding=(0, 10, 0, 0))
        activity = ttk.Frame(tabs, style="Card.TFrame")
        tabs.add(preview, text="Preview")
        tabs.add(activity, text="Activity")
        preview.columnconfigure(0, weight=1)
        preview.rowconfigure(1, weight=1)
        buttons = ttk.Frame(preview, style="Card.TFrame")
        buttons.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ttk.Button(buttons, text="Preview monitor", command=self.preview_monitor).pack(side="left")
        ttk.Button(buttons, text="Open image…", command=self.open_image).pack(side="left", padx=6)
        ttk.Checkbutton(buttons, text="Show original", variable=self.show_original,
                        command=self._redraw).pack(side="right")
        self.canvas = tk.Canvas(preview, bg="#e8eef6", highlightthickness=0, height=260, width=520)
        self.canvas.grid(row=1, column=0, sticky="nsew")
        self.canvas.bind("<Configure>", lambda _: self._redraw())
        self.canvas.bind("<Button-1>", self._move_boundary)
        self.canvas.bind("<B1-Motion>", self._move_boundary)
        ttk.Label(preview, text="Footer detail", style="Muted.TLabel").grid(row=2, column=0, sticky="w", pady=(10, 5))
        self.detail = tk.Canvas(preview, bg="#e8eef6", highlightthickness=0, height=90, width=520)
        self.detail.grid(row=3, column=0, sticky="ew")
        self.detail.bind("<Configure>", lambda _: self._redraw())
        ttk.Label(preview, textvariable=self.footer_status, style="Card.TLabel", wraplength=590).grid(row=4, column=0, sticky="w", pady=(10, 4))
        ttk.Label(preview, text="Drag near the bottom of the preview to set the cover by hand.",
                  style="Muted.TLabel", wraplength=590).grid(row=5, column=0, sticky="w")
        self.log = tk.Text(activity, wrap="word", font=("Consolas", 10), bg="#f8faff", fg=INK,
                           relief="flat", state="disabled", padx=10, pady=10, width=50, height=15)
        self.log.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(activity, command=self.log.yview)
        scrollbar.pack(side="right", fill="y")
        self.log.configure(yscrollcommand=scrollbar.set)
        ttk.Label(right, text="Original screenshots are kept. Covers remain editable in PowerPoint.",
                  style="Muted.TLabel", wraplength=590).grid(row=3, column=0, sticky="w", pady=(12, 0))
        bottom = ttk.Frame(self, padding=(24, 12, 24, 18))
        bottom.pack(fill="x")
        self.progress = ttk.Progressbar(bottom, maximum=100)
        self.progress.pack(fill="x", pady=(0, 10))
        actions = ttk.Frame(bottom)
        actions.pack(fill="x")
        ttk.Label(actions, textvariable=self.status, wraplength=630).pack(side="left", fill="x", expand=True)
        self.folder_button = ttk.Button(actions, text="Captures folder", command=self.open_folder)
        self.folder_button.pack(side="left", padx=5)
        self.stop_button = ttk.Button(actions, text="Stop", command=self.stop, state="disabled")
        self.stop_button.pack(side="left", padx=5)
        self.start_button = ttk.Button(actions, text="Start capture", style="Primary.TButton", command=self.start)
        self.start_button.pack(side="left", padx=(5, 0))
        self._redraw()

    def _placement_changed(self):
        if not self.busy:
            self.start_spin.configure(state="disabled" if self.vars["placement"].get() == "Append to end" else "normal")

    def refresh(self):
        if self.busy:
            return
        try:
            self.monitors = screen_capture.get_monitors()[1:]
            labels = [f"Monitor {m.index}   •   {m.width} × {m.height}   ({m.left}, {m.top})" for m in self.monitors]
            self.monitor_box.configure(values=labels)
            wanted = int(self.vars["monitor"].get())
            selected = next((i for i, m in enumerate(self.monitors) if m.index == wanted), 0)
            if labels:
                self.monitor_box.current(selected)
                self._monitor_changed()
            else:
                self.monitor_text.set("")
            previous = self.deck_text.get()
            self.decks = runner.list_decks()
            labels = [f"{d.name}   ({d.slides} slides)" for d in self.decks]
            self.deck_box.configure(values=labels)
            if labels:
                selected = labels.index(previous) if previous in labels else next((i for i, d in enumerate(self.decks) if d.active), 0)
                self.deck_box.current(selected)
            else:
                self.deck_text.set("")
            self._deck_note()
        except Exception as exc:
            self.decks = []
            self.deck_box.configure(values=[])
            self.deck_text.set("")
            self.deck_note.configure(text="Open a desktop PowerPoint deck, then click Refresh.")
            self._log(f"Refresh: {exc}")

    def _monitor_changed(self, _event=None):
        index = self.monitor_box.current()
        if index < 0 or index >= len(self.monitors):
            return
        monitor = self.monitors[index]
        self.vars["monitor"].set(str(monitor.index))
        old = self.source_box.current()
        old_hwnd = self.sources[old].hwnd if 0 <= old < len(self.sources) else None
        self.sources = runner.source_windows(monitor)
        labels = [f"{s.title or s.process_name}  [window {s.hwnd}]" for s in self.sources]
        self.source_box.configure(values=labels)
        if labels:
            self.source_box.current(next((i for i, s in enumerate(self.sources) if s.hwnd == old_hwnd), 0))
        else:
            self.source_text.set("")
        if self.original is not None:
            self.status.set("Monitor changed. Preview it again before starting.")

    def _deck_note(self):
        index = self.deck_box.current()
        self.deck_note.configure(text=(self.decks[index].full_name if 0 <= index < len(self.decks)
                                      else "Open your target deck in desktop PowerPoint, then Refresh."))

    def read_settings(self):
        result = Settings()
        for key, default in vars(result).copy().items():
            value = self.vars[key].get()
            try:
                value = bool(value) if isinstance(default, bool) else type(default)(value)
            except (ValueError, TypeError):
                raise ValueError(f"Enter a valid {key.replace('_', ' ')}.") from None
            setattr(result, key, value)
        result.validate()
        return result

    def source(self):
        index = self.source_box.current()
        if index < 0 or index >= len(self.sources):
            raise ValueError("Open the source presentation in a browser on the capture monitor, then click Refresh.")
        return self.sources[index]

    def _set_busy(self, busy):
        self.busy = busy
        if busy:
            self.disabled = []
            def visit(parent):
                for child in parent.winfo_children():
                    if isinstance(child, (ttk.Button, ttk.Checkbutton, ttk.Combobox, ttk.Spinbox)):
                        if child is not self.stop_button:
                            self.disabled.append((child, str(child.cget("state"))))
                            child.configure(state="disabled")
                    visit(child)
            visit(self)
            self.stop_button.configure(state="normal")
        else:
            for child, state in self.disabled:
                child.configure(state=state)
            self.disabled = []
            self.stop_button.configure(state="disabled")
            self._placement_changed()

    def start(self):
        if self.busy:
            return
        try:
            settings = self.read_settings()
            source = self.source()
            if settings.mode == "Dual monitor" and len(self.monitors) < 2:
                raise ValueError("Only one monitor is connected. Select Single monitor.")
            deck_name = ""
            if not settings.dry_run:
                index = self.deck_box.current()
                if index < 0 or index >= len(self.decks):
                    raise ValueError("Choose an open PowerPoint deck. Click Refresh after opening it.")
                deck_name = self.decks[index].full_name
                ctx = runner.connect_deck(deck_name)
                if settings.placement != "Append to end":
                    validate_start_slide(ctx.presentation, settings.start_slide)
                if settings.save_at_end and not str(ctx.presentation.Path):
                    raise ValueError("Save this deck in PowerPoint once before enabling Save at end.")
                ctx = None
            save_settings(settings)
        except Exception as exc:
            messagebox.showerror("Check capture settings", str(exc), parent=self)
            return
        self.control = runner.RunControl()
        self.progress.configure(value=0, maximum=settings.quantity)
        self._set_busy(True)
        self._log(f"Starting {settings.mode.lower()} capture: {settings.quantity} screens; footer {settings.footer.lower()}.")
        self.status.set("Preparing capture… Ctrl+Alt+X stops at any time.")
        self.iconify()
        threading.Thread(target=runner.run_capture, args=(settings, deck_name, source.hwnd, self.control,
                         lambda kind, value: self.events.put((kind, value))), daemon=True).start()

    def preview_monitor(self):
        if self.busy:
            return
        try:
            source = self.source()
            index = self.monitor_box.current()
            monitor = self.monitors[index]
        except Exception as exc:
            messagebox.showerror("Preview source", str(exc), parent=self)
            return
        self.control = runner.RunControl()
        self.preview_error = None
        self._set_busy(True)
        self.status.set("Preparing monitor preview…")
        self.iconify()
        def work():
            try:
                self.control.wait(.5)
                runner.focus_source(source.hwnd, monitor)
                self.control.wait(.5)
                runner.verify_focus(source.hwnd)
                path = screen_capture.capture_monitor_png(monitor, DATA_DIR / "preview", 1)
                self.events.put(("sample", str(path)))
            except runner.Stopped:
                pass
            except Exception as exc:
                self.events.put(("preview_error", str(exc)))
            finally:
                self.events.put(("preview_done", None))
        threading.Thread(target=work, daemon=True).start()

    def open_image(self):
        path = filedialog.askopenfilename(parent=self, title="Preview a screenshot", filetypes=[("Images", "*.png *.jpg *.jpeg *.bmp"), ("All files", "*.*")])
        if path:
            self.load_image(path)

    def load_image(self, path):
        try:
            with Image.open(path) as image:
                self.original = image.convert("RGB")
            self._redraw()
        except Exception as exc:
            self._log(f"Could not load preview: {exc}")

    def _redraw(self):
        if not hasattr(self, "canvas"):
            return
        self.canvas.delete("all")
        self.detail.delete("all")
        width, height = max(100, self.canvas.winfo_width()), max(100, self.canvas.winfo_height())
        if self.original is None:
            self.canvas.create_text(width / 2, height / 2, text="Preview your monitor or open a screenshot.",
                                    font=("Segoe UI", 12), fill=MUTED, justify="center", width=max(100, width - 30))
            return
        try:
            result = detect_footer(self.original, self.vars["footer"].get(), float(self.vars["manual_top"].get()), int(self.vars["margin"].get()))
        except ValueError:
            self.footer_status.set("Enter a valid footer position and gap.")
            return
        self.last_result = result
        self.footer_status.set(result.message)
        display = self.original if self.show_original.get() else render_preview(self.original, result)
        size = (width - 8, height - 8)
        small = display.copy()
        small.thumbnail(size, Image.Resampling.LANCZOS)
        x, y = (width - small.width) // 2, (height - small.height) // 2
        self.preview_bounds = (x, y, small.width, small.height)
        self.photo = ImageTk.PhotoImage(small)
        self.canvas.create_image(x, y, anchor="nw", image=self.photo)
        if result.top is not None:
            line_y = y + result.top / display.height * small.height
            self.canvas.create_line(x, line_y, x + small.width, line_y, fill=ACCENT, dash=(5, 4))
        crop = display.crop((0, int(display.height * .86), display.width, display.height))
        crop.thumbnail((max(100, self.detail.winfo_width()) - 8, 86), Image.Resampling.LANCZOS)
        self.detail_photo = ImageTk.PhotoImage(crop)
        self.detail.create_image(self.detail.winfo_width() / 2, 45, image=self.detail_photo)

    def _move_boundary(self, event):
        if self.busy or not self.preview_bounds or self.original is None:
            return
        x, y, w, h = self.preview_bounds
        percent = (event.y - y) / h * 100
        if x <= event.x <= x + w and 70 <= percent <= 99.5:
            self.vars["footer"].set("Manual")
            self.vars["manual_top"].set(f"{percent:.2f}")

    def _log(self, text):
        self.log.configure(state="normal")
        self.log.insert("end", f"{time.strftime('%H:%M:%S')}  {text}\n\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _poll(self):
        try:
            while True:
                kind, value = self.events.get_nowait()
                if kind == "log":
                    self._log(value)
                elif kind == "status":
                    self.status.set(value)
                elif kind == "folder":
                    self.last_folder = value
                elif kind == "progress":
                    count, total = value
                    self.progress.configure(value=count, maximum=total)
                    self.status.set(f"Captured {count} of {total} screens.  Ctrl+Alt+X to stop.")
                elif kind == "preview":
                    path, _ = value
                    self.load_image(path)
                elif kind == "sample":
                    self.load_image(value)
                elif kind == "preview_error":
                    self.preview_error = value
                    self._log(value)
                    self.status.set(value)
                elif kind == "preview_done":
                    self._restore()
                    if self.preview_error:
                        self.status.set(self.preview_error)
                    elif self.original is not None:
                        self.status.set("Preview ready. Adjust the footer, then start capture.")
                elif kind == "done":
                    self.last_folder = value["folder"]
                    suffix = "Images only; PowerPoint unchanged." if value["dry_run"] else ("PowerPoint saved." if value["saved"] else "Save your changes in PowerPoint when ready.")
                    self.status.set(f"{value['status'].capitalize()} — {value['count']} captures. {suffix}")
                    self._log(self.status.get())
                    self._restore()
                    if value["error"] and not self.closing:
                        messagebox.showerror("Capture stopped", value["error"] + f"\n\nCompleted captures: {value['count']}.\nSee Activity and the captures folder for details.", parent=self)
        except queue.Empty:
            pass
        if self.closing and not self.busy:
            self.destroy()
            return
        self.after(100, self._poll)

    def _restore(self):
        self._set_busy(False)
        if not self.closing:
            self.deiconify()
            self.lift()

    def stop(self):
        if self.control:
            self.control.stop.set()
            self.status.set("Stopping after the current operation…")

    def open_folder(self):
        path = Path(self.last_folder) if self.last_folder else DATA_DIR / "captures"
        path.mkdir(parents=True, exist_ok=True)
        os.startfile(path)

    def close(self):
        try:
            save_settings(self.read_settings())
        except (ValueError, OSError):
            pass
        if self.busy:
            self.closing = True
            self.stop()
        else:
            self.destroy()


def main():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except (AttributeError, OSError):
        pass
    parser = argparse.ArgumentParser(description="Capture a browser slideshow into PowerPoint.")
    parser.add_argument("--sample", help="Load an image into the footer preview at launch")
    args = parser.parse_args()
    app = ScreenshotStudio(args.sample)
    app.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        import traceback
        DATA_DIR.mkdir(parents=True, exist_ok=True)
        report = DATA_DIR / "startup-error.txt"
        report.write_text(traceback.format_exc(), encoding="utf-8")
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("SlideGrab", f"Could not start. Details saved to:\n{report}")
        root.destroy()
        sys.exit(1)
