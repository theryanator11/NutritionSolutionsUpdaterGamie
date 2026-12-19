"""Tkinter desktop interface for selecting, previewing and updating meal files."""
from __future__ import annotations

import os
import queue
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from excel_reader import read_source
from models import TITLE, Problem, date_text, parse_bound, range_text
from practice import practice_source
from settings import preferences, remember
from updater import apply, prepare

INK, MUTED, TEAL, HOVER = "#152E40", "#4B6070", "#10665F", "#094C47"
BG, WHITE, LINE, SOFT = "#F3F6F8", "#FFFFFF", "#D9E3E8", "#E4F3EF"
AMBER, PALE = "#814809", "#FFF2D8"
FONT = "Segoe UI" if sys.platform == "win32" else ("Helvetica" if sys.platform == "darwin" else "DejaVu Sans")


def label(parent, text, size=10, bold=False, fg=INK, **kw):
    return tk.Label(parent, text=text, font=(FONT, size, "bold" if bold else "normal"), fg=fg,
                    bg=parent["bg"], anchor="w", justify="left", bd=0, padx=0, pady=0, **kw)


def button(parent, text, command, primary=False, **kw):
    normal, hover = (TEAL, HOVER) if primary else ("#E5EDF1", "#D7E5EA")
    fg = WHITE if primary else "#204454"
    b = tk.Button(parent, text=text, command=command, font=(FONT, 10, "bold"), relief="flat",
                  bd=0, padx=13, pady=9 if primary else 7, cursor="hand2", bg=normal, fg=fg,
                  activebackground=hover, activeforeground=fg, disabledforeground="#81949D",
                  highlightthickness=1, highlightbackground=parent["bg"], highlightcolor="#377BCC", **kw)
    b.bind("<Enter>", lambda _: b.configure(bg=hover) if b["state"] != "disabled" else None)
    b.bind("<Leave>", lambda _: b.configure(bg=normal))
    b.bind("<Return>", lambda _: b.invoke())
    return b


def center(win, parent=None):
    win.update_idletasks()
    w, h = win.winfo_reqwidth(), win.winfo_reqheight()
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    x, y = (sw - w) // 2, (sh - h) // 2 - 18
    if parent:
        x = parent.winfo_rootx() + (parent.winfo_width() - w) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - h) // 2
    win.geometry(f"+{max(0, min(x, sw - w))}+{max(0, min(y, sh - h - 60))}")


def quantity(n, singular, plural=None):
    return f"{n:,} {singular if n == 1 else (plural or singular + 's')}"


def short(text, length=59):
    if len(text) <= length:
        return text
    return text[:14] + "…" + text[-(length - 15):]


class App:
    """Keep spreadsheet work in a worker thread and handle all Tk events here."""

    def __init__(self, root, auto_open=True):
        self.root = root
        root.title(TITLE)
        root.configure(bg=BG)
        root.protocol("WM_DELETE_WINDOW", self.close)
        self.busy = False
        self.plan = self.result = None
        self.path = self.folder = None
        self.last_dir, self.saved_folder, self.start, self.end = preferences()
        self.practice_dir = None
        self.day = 0
        self.events = queue.Queue()
        self.buttons = []
        # Use screen-relative spacing on smaller laptop displays.
        scale = float(root.tk.call("tk", "scaling"))
        if root.winfo_screenheight() / scale < 485 or root.winfo_screenwidth() / scale < 560:
            scale = min(scale, root.winfo_screenheight() / 490, root.winfo_screenwidth() / 565)
            root.tk.call("tk", "scaling", scale)
        px = lambda n: round(n * scale / 1.333)
        pad = px(24)
        frame = tk.Frame(root, bg=BG)
        frame.pack(fill="both", expand=True, padx=pad, pady=px(19))
        top = tk.Frame(frame, bg=BG)
        top.pack(fill="x", pady=(0, px(17)))
        size = px(44)
        icon = tk.Canvas(top, width=size, height=size, bg=TEAL, highlightthickness=0)
        icon.pack(side="left", padx=(0, px(13)))
        icon.create_rectangle(px(10), px(10), px(33), px(33), outline=WHITE, width=2)
        for y in (17, 25):
            icon.create_line(px(10), px(y), px(33), px(y), fill=WHITE, width=1)
        icon.create_line(px(18), px(17), px(18), px(33), fill=WHITE)
        name = tk.Frame(top, bg=BG)
        name.pack(side="left")
        label(name, "Patient meal files", 18, True).pack(anchor="w")
        label(name, "One Excel file per patient, sorted by delivery date.", 10, fg=MUTED).pack(anchor="w")
        self.demo = button(top, "Try example", self.practice)
        self.demo.pack(side="right")
        card = tk.Frame(frame, bg=WHITE, highlightbackground=LINE, highlightthickness=1)
        card.pack(fill="x")
        self.fields = []
        for n, (title, action, cmd) in enumerate([
            ("Delivery workbook", "Choose file", self.choose),
            ("Patient folder", "Change folder", self.change_folder),
            ("Delivery dates", "Set dates", self.change_dates)
        ]):
            if n:
                tk.Frame(card, height=1, bg=LINE).pack(fill="x", padx=px(16))
            row = tk.Frame(card, bg=WHITE)
            row.pack(fill="x", padx=px(17), pady=px(12))
            num = label(row, str(n + 1), 10, True, TEAL, width=3)
            num.configure(bg=SOFT, anchor="center", pady=px(4))
            num.pack(side="left", padx=(0, px(14)))
            block = tk.Frame(row, bg=WHITE)
            block.pack(side="left", fill="x", expand=True)
            label(block, title, 11, True).pack(anchor="w")
            value = label(block, "", 10, fg=MUTED, width=55)
            value.pack(anchor="w", pady=(3, 0))
            self.fields.append(value)
            b = button(row, action, cmd, width=13, primary=n == 0)
            b.pack(side="right", padx=(px(12), 0))
            self.buttons.append(b)
        self.panel = tk.Frame(frame, bg=SOFT)
        self.panel.pack(fill="x", pady=(px(14), 0))
        self.heading = label(self.panel, "", 11, True, TEAL)
        self.heading.pack(fill="x", padx=px(16), pady=(px(12), 4))
        self.desc = label(self.panel, "", 10, fg=MUTED, height=2, wraplength=px(649))
        self.desc.pack(fill="x", padx=px(16), pady=(0, px(10)))
        style = ttk.Style()
        style.configure("Meals.Horizontal.TProgressbar", troughcolor=LINE, background=TEAL, thickness=5)
        self.bar = ttk.Progressbar(frame, style="Meals.Horizontal.TProgressbar", maximum=100)
        self.bar.pack(fill="x", pady=(0, px(15)))
        bottom = tk.Frame(frame, bg=BG)
        bottom.pack(fill="x")
        self.details = button(bottom, "View details", self.show_details)
        self.details.pack(side="left")
        self.open_btn = button(bottom, "Open folder", self.open_folder)
        self.open_btn.pack(side="left", padx=(px(9), 0))
        self.run_btn = button(bottom, "Update patient files", self.run, True, width=20)
        self.run_btn.pack(side="right")
        label(frame, "Use the full workbook. Excel row filters are ignored. This app does not upload files.",
              9, fg=MUTED).pack(anchor="w", pady=(px(15), 0))
        self.refresh_fields()
        self.notice("Choose the updated Excel workbook",
                    "Check the folder and dates before updating. The app remembers them for next time.")
        self.controls()
        root.resizable(False, False)
        center(root)
        if auto_open:
            root.after(230, self.choose)

    def refresh_fields(self):
        self.fields[0].configure(text=short(self.path.name, 51) if self.path else "Choose the workbook with all patients.")
        target = self.folder or self.saved_folder
        self.fields[1].configure(text=short(str(target), 51) if target else "Defaults to Patient files beside the workbook.")
        self.fields[2].configure(text=range_text(self.start, self.end))

    def notice(self, heading, desc, alert=False):
        bg = PALE if alert else SOFT
        self.panel.configure(bg=bg)
        self.heading.configure(bg=bg, text=heading, fg=AMBER if alert else TEAL)
        self.desc.configure(bg=bg, text=desc)

    def controls(self):
        def enable(widget, flag):
            widget.configure(state="normal" if flag and not self.busy else "disabled")
        for i, b in enumerate(self.buttons):
            enable(b, i == 0 or (self.path and not self.day))
        self.demo.configure(text={0:"Try example", 1:"Try day 2", 2:"Exit example"}[self.day])
        enable(self.demo, True)
        enable(self.details, self.plan)
        enable(self.open_btn, self.folder and self.folder.is_dir())
        enable(self.run_btn, self.plan and self.plan.jobs and self.result is None)
        self.run_btn.configure(bg=TEAL if self.run_btn["state"] == "normal" else "#DCE5E9")

    def choose(self):
        if self.busy:
            return
        fn = filedialog.askopenfilename(parent=self.root, title="Choose the full delivery workbook",
            initialdir=str(self.last_dir) if self.last_dir.is_dir() else str(Path.home()),
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm *.xls *.XLSX *.XLSM *.XLS"), ("All files", "*.*")])
        if not fn:
            return
        if self.day:
            self.restore()
        self.path = Path(fn)
        self.last_dir = self.path.parent
        self.folder = self.saved_folder or (self.path.parent / "Patient files")
        if self.saved_folder and not self.folder.is_dir():
            if not messagebox.askyesno("Folder unavailable", "The previous patient folder is missing.\n\n"
                  + str(self.folder) + "\n\nCreate it again when you update? Choose No to select a different folder.",
                  parent=self.root, default="no"):
                new = filedialog.askdirectory(parent=self.root, title="Choose the patient folder", initialdir=str(self.last_dir))
                if not new:
                    self.restore()
                    return
                self.folder = Path(new)
        self.preview()

    def change_folder(self):
        picked = filedialog.askdirectory(parent=self.root, title="Choose a private folder for patient files",
            initialdir=str(self.folder if self.folder.is_dir() else self.last_dir))
        if picked:
            self.folder = Path(picked)
            self.preview(self.plan.snap if self.plan else None)

    def change_dates(self):
        win = tk.Toplevel(self.root, bg=WHITE)
        win.title("Delivery dates")
        win.transient(self.root)
        win.resizable(False, False)
        box = tk.Frame(win, bg=WHITE)
        box.pack(padx=23, pady=20)
        label(box, "Choose delivery dates", 14, True).pack(anchor="w")
        label(box, "Use MM/DD/YYYY. Leave either limit empty for no cutoff.\nBoth dates are included.", 10,
              fg=MUTED).pack(anchor="w", pady=(5, 18))
        values = []
        for title, value in (("Start date", self.start), ("End date", self.end)):
            row = tk.Frame(box, bg=WHITE)
            row.pack(fill="x", pady=4)
            label(row, title, 10, True, width=14).pack(side="left")
            entry = ttk.Entry(row, font=(FONT, 11), width=19)
            entry.insert(0, date_text(value))
            entry.pack(side="right")
            values.append(entry)
        def save():
            try:
                start, end = [parse_bound(v.get()) for v in values]
                if start and end and start > end:
                    raise Problem("Start date must be on or before end date.")
            except Problem as e:
                messagebox.showwarning("Check the dates", str(e), parent=win)
                return
            self.start, self.end = start, end
            win.destroy()
            self.preview()
        actions = tk.Frame(box, bg=WHITE)
        actions.pack(fill="x", pady=(20, 0))
        button(actions, "All dates", lambda: [v.delete(0, "end") for v in values]).pack(side="left")
        button(actions, "Apply", save, True).pack(side="right")
        for entry in values:
            entry.bind("<Return>", lambda _: save())
        win.bind("<Escape>", lambda _: win.destroy())
        center(win, self.root)
        win.grab_set()
        values[0].focus_set()

    def dispatch(self, fn, success, msg):
        self.busy = True
        self.controls()
        self.notice(msg, "Please wait for this step to finish.")
        self.bar.configure(mode="indeterminate")
        self.bar.start(12)
        def progress(text, n, total):
            if not total or n == total or n == 1 or n % max(1, total // 100) == 0:
                self.events.put(("progress", (text, n, total)))
        def work():
            try:
                self.events.put(("done", fn(progress)))
            except Exception as e:
                self.events.put(("error", e))
        def poll():
            last = None
            while True:
                try:
                    event, value = self.events.get_nowait()
                except queue.Empty:
                    break
                if event == "progress":
                    last = value
                    continue
                self.busy = False
                self.bar.stop()
                self.bar.configure(mode="determinate", value=0)
                if event == "done":
                    success(value)
                else:
                    self.plan = self.result = None
                    msg = ("Close open Excel files and check that you can access both folders." if isinstance(value, PermissionError)
                           else "Could not find a file or folder. Choose the full workbook again." if isinstance(value, FileNotFoundError)
                           else str(value) if isinstance(value, Problem)
                           else f"Please check the saved workbook and folder, then try again. ({type(value).__name__})")
                    self.notice("Could not complete this step", msg, True)
                    messagebox.showerror(TITLE, msg, parent=self.root)
                self.controls()
                return
            if last:
                text, n, total = last
                if total:
                    self.bar.stop()
                    self.bar.configure(mode="determinate", value=100 * n / total)
                self.notice(text, f"{n:,} of {total:,}" if total else "Reading the saved workbook. This may take a moment.")
            self.root.after(60, poll)
        threading.Thread(target=work, daemon=True).start()
        self.root.after(50, poll)

    def preview(self, snap=None):
        self.refresh_fields()
        self.plan = self.result = None
        self.bar.configure(value=0)
        def work(cb):
            data = snap or read_source(self.path, self.start, self.end, cb)
            return prepare(data, self.folder, cb)
        self.dispatch(work, self.review, "Reading deliveries")

    def review(self, plan):
        self.plan = plan
        s = plan.snap
        title = "    •    ".join((quantity(len(s.people), "patient"), quantity(s.count, "delivery", "deliveries"),
                                  quantity(len(s.sheets), "tab")))
        line = f"{plan.new:,} new    •    {plan.changes:,} to update    •    {plan.unchanged:,} unchanged"
        issues = []
        if s.warnings:
            issues.append(quantity(len(s.warnings), "source note"))
        if plan.blocked:
            issues.append(f"{len(plan.blocked):,} protected")
        if plan.absent:
            issues.append(f"{len(plan.absent):,} unmatched")
        if plan.shorter:
            issues.append(f"{plan.shorter:,} shorter")
        if not s.people:
            self.notice("No eligible deliveries", "Check the dates and View details. No patient files will change.", True)
        elif self.day:
            self.notice(f"Practice day {self.day}    •    {title}", line + "\nExample data uses a separate practice folder.")
        elif issues:
            self.notice(title, line + "\n" + "  •  ".join(issues) + "  —  View details", True)
        else:
            if not plan.jobs:
                title = "All patient files are current"
            self.notice(title, line + "\n" + s.span)
            if not plan.jobs:
                self.save_prefs()

    def run(self):
        if self.busy or not self.plan or not self.plan.jobs or self.result:
            return
        p = self.plan
        if p.shorter:
            if not messagebox.askyesno("Check the date range", f"{p.shorter:,} existing file(s) would lose dates or have fewer rows.\n\n"
                    "Use the full cumulative workbook to keep history. To export a smaller date range separately, choose a different folder.\n\n"
                    "Replace these histories and continue with the update?", parent=self.root, default="no", icon="warning"):
                return
        self.dispatch(lambda cb: apply(p, allow_shorter=True, progress=cb), self.finished, "Saving patient files")

    def save_prefs(self):
        if self.day:
            return
        self.saved_folder = self.folder
        try:
            remember(self.plan)
        except OSError:
            messagebox.showwarning(TITLE, "Could not remember these folders. You can choose them again next time.", parent=self.root)

    def finished(self, result):
        self.result = result
        self.bar.configure(value=100)
        p = self.plan
        if result.made or result.updated:
            self.save_prefs()
        first = result.summary(p)
        extra = []
        if result.failed:
            extra.append(f"{len(result.failed):,} failed")
        if p.blocked:
            extra.append(f"{len(p.blocked):,} protected")
        if p.absent:
            extra.append(f"{len(p.absent):,} unmatched")
        if p.snap.warnings:
            extra.append(quantity(len(p.snap.warnings), "source note"))
        if extra:
            self.notice("Review the update", first + "\n" + "  •  ".join(extra) + "  —  View details", True)
        elif self.day == 1:
            self.notice("Practice day 1 complete", first + "\nChoose Try day 2 to add a patient and correct a delivery.")
        elif self.day == 2:
            self.notice("Practice day 2 complete", first + "\nOpen the practice folder to check the three files, or exit the example.")
        else:
            self.notice("Update complete", first + "\nOpen the folder to view patient files.")
        if result.failed:
            self.show_details()

    def show_details(self):
        if not self.plan:
            return
        win = tk.Toplevel(self.root, bg=BG)
        win.title("Update details")
        win.transient(self.root)
        text = ScrolledText(win, width=78, height=22, wrap="word", font=(FONT, 10), relief="flat",
                            fg=INK, bg=WHITE, padx=15, pady=12, spacing3=4)
        text.pack(fill="both", expand=True, padx=15, pady=(15, 0))
        report = self.result.report(self.plan) if self.result else self.plan.report()
        text.tag_configure("title", foreground=TEAL, font=(FONT, 10, "bold"))
        for line in report.splitlines():
            text.insert("end", line + "\n", "title" if line.split("  ·")[0].isupper() else "")
        text.configure(state="disabled")
        button(win, "Close", win.destroy, True).pack(anchor="e", padx=15, pady=10)
        win.bind("<Escape>", lambda _: win.destroy())
        center(win, self.root)

    def practice(self):
        if self.day == 2:
            self.restore()
            return
        if not self.day:
            self.practice_dir = Path(tempfile.mkdtemp(prefix="MealPractice-"))
        self.day += 1
        self.start = self.end = None
        self.path = practice_source(self.practice_dir, self.day == 2)
        self.folder = self.practice_dir / "Practice files"
        self.preview()

    def restore(self):
        self.last_dir, self.saved_folder, self.start, self.end = preferences()
        self.day = 0
        self.path = self.folder = self.plan = self.result = None
        self.refresh_fields()
        self.controls()
        self.bar.configure(value=0)
        self.notice("Choose the updated Excel workbook", "Check the folder and dates before updating.")

    def open_folder(self):
        try:
            if sys.platform == "win32":
                os.startfile(str(self.folder))
            else:
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(self.folder)])
        except OSError:
            messagebox.showinfo("Patient folder", str(self.folder), parent=self.root)

    def close(self):
        if self.busy:
            messagebox.showinfo(TITLE, "Please wait for this step to finish before closing.", parent=self.root)
            return
        self.root.destroy()
