import os
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk

from rfi_processor import SUPPORTED_SUFFIXES, process_files

APP_NAME = "RFI-Flight ASCII Processor"

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# "SF Pro Display" only exists on macOS; Tk silently falls back to a plain font elsewhere
if sys.platform == "win32":
    FONT = "Segoe UI"
elif sys.platform == "darwin":
    FONT = "SF Pro Display"
else:
    FONT = "Helvetica"

# ===== COLOURS =====
BG = "#16181d"
PANEL = "#1f2229"
PANEL_ALT = "#272b34"
BORDER = "#323743"
TEXT = "#e8eaed"
MUTED = "#8b93a1"
ACCENT = "#2f7de1"
ACCENT_HOVER = "#2566bb"

# Same meaning as the fills in the Excel report, tuned for a dark background.
# status -> (accent colour, table row tint)
STATUS_STYLE = {
    "Found": ("#3fb950", "#1d3326"),
    "Margin only": ("#d29922", "#3a3020"),
    "Not found": ("#f85149", "#3d2226"),
    "Skipped": ("#8b93a1", "#262a31"),
}

# (summary key, heading, width, anchor)
TABLE_COLUMNS = [
    ("#", "#", 34, "center"),
    ("Status", "Status", 92, "w"),
    ("ICAO", "ICAO", 82, "w"),
    ("TAN", "TAN", 72, "w"),
    ("Window (IST)", "Window (IST)", 168, "w"),
    ("Pings", "Pings", 52, "e"),
    ("Coverage %", "Coverage", 74, "e"),
    ("Position check", "Position", 88, "w"),
    ("Note", "Note", 220, "w"),
]


def shorten_name(path, max_len=28):
    name = os.path.basename(path)
    if len(name) <= max_len:
        return name
    keep = max_len - 3
    return name[:keep // 2 + 1] + "..." + name[-(keep // 2):]


def is_excel(path):
    return path.lower().endswith((".xlsx", ".xlsm", ".xls"))


def is_table(path):
    return os.path.splitext(path)[1].lower() in SUPPORTED_SUFFIXES


def open_path(path):
    """Open a file or folder with the system's default application."""
    if sys.platform == "win32":
        os.startfile(path)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def fmt(value):
    if value is None or value == "":
        return ""
    if isinstance(value, float):
        return f"{value:.0f}" if value.is_integer() else f"{value:.1f}"
    return str(value)


ASCII_FILETYPES = [
    ("ASCII data (Excel, CSV, text)", " ".join("*" + s for s in sorted(SUPPORTED_SUFFIXES))),
    ("All files", "*.*"),
]
REF_FILETYPES = [("Excel / CSV", "*.xlsx *.xlsm *.xls *.csv")]


class StepCard(ctk.CTkFrame):
    """One numbered input step: badge, title, hint, button and the chosen file."""

    def __init__(self, master, number, title, hint, button_text, command):
        super().__init__(master, fg_color=PANEL_ALT, corner_radius=12)
        self.grid_columnconfigure(1, weight=1)
        self.number, self.hint = number, hint     # the hint shows until a file is chosen

        self.badge = ctk.CTkLabel(
            self, text=str(number), width=26, height=26, corner_radius=13,
            fg_color=BORDER, text_color=TEXT, font=(FONT, 12, "bold"),
        )
        self.badge.grid(row=0, column=0, padx=(12, 10), pady=(12, 0), sticky="w")

        ctk.CTkLabel(self, text=title, font=(FONT, 14, "bold"), text_color=TEXT, anchor="w") \
            .grid(row=0, column=1, sticky="w", pady=(12, 0), padx=(0, 14))

        row = ctk.CTkFrame(self, fg_color=PANEL, corner_radius=8)
        row.grid(row=1, column=0, columnspan=2, sticky="ew", padx=12, pady=(8, 12))
        row.grid_columnconfigure(0, weight=1)

        self.value = ctk.CTkLabel(row, text="", font=(FONT, 12), text_color=MUTED, anchor="w")
        self.value.grid(row=0, column=0, sticky="ew", padx=(12, 8))

        self.button = ctk.CTkButton(
            row, text=button_text, width=96, height=30, corner_radius=6, font=(FONT, 12),
            fg_color="transparent", border_width=1, border_color=ACCENT,
            hover_color=PANEL_ALT, text_color=TEXT, command=command,
        )
        self.button.grid(row=0, column=1, padx=4, pady=4)

    def set_value(self, text, done):
        self.value.configure(text=text, text_color=TEXT if done else MUTED)
        self.badge.configure(fg_color=STATUS_STYLE["Found"][0] if done else BORDER,
                             text="✓" if done else self.badge.cget("text"))

    def reset(self):
        self.value.configure(text=self.hint, text_color=MUTED)
        self.badge.configure(fg_color=BORDER, text=str(self.number))

    def set_enabled(self, enabled):
        self.button.configure(state="normal" if enabled else "disabled")


class StatTile(ctk.CTkFrame):
    """A clickable count for one status. Clicking it filters the table."""

    def __init__(self, master, status, on_click):
        super().__init__(master, fg_color=PANEL_ALT, corner_radius=12,
                         border_width=2, border_color=PANEL_ALT)
        self.status = status
        colour = STATUS_STYLE[status][0]

        self.stripe = ctk.CTkFrame(self, width=4, height=48, corner_radius=2, fg_color=colour)
        self.stripe.pack(side="left", fill="y", padx=(12, 0), pady=14)

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(side="left", fill="both", expand=True, padx=12, pady=10)
        self.count = ctk.CTkLabel(body, text="–", font=(FONT, 30, "bold"),
                                  text_color=TEXT, anchor="w")
        self.count.pack(anchor="w")
        self.label = ctk.CTkLabel(body, text=status, font=(FONT, 12), text_color=MUTED, anchor="w")
        self.label.pack(anchor="w")

        for widget in (self, body, self.count, self.label, self.stripe):
            widget.bind("<Button-1>", lambda _e: on_click(status))
            widget.configure(cursor="hand2")

    def set_count(self, n):
        self.count.configure(text="–" if n is None else str(n))

    def set_selected(self, selected):
        self.configure(border_color=STATUS_STYLE[self.status][0] if selected else PANEL_ALT)


class App(ctk.CTk):
    def __init__(self):
        super().__init__(fg_color=BG)

        self.title(APP_NAME)
        self._fit_to_screen(1320, 800)
        self.minsize(1060, 640)

        self.gt_file = ""
        self.raw_files = []
        self.output_file = ""
        self.processing = False
        self.result = None
        self.filter = None

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_header()
        self._build_sidebar()
        self._build_results()
        self._show_empty_state()

    # ===== LAYOUT =====

    def _fit_to_screen(self, width, height):
        """Use the preferred size when it fits, otherwise shrink to the screen; centre the window."""
        scale = ctk.ScalingTracker.get_window_scaling(self)
        screen_w = self.winfo_screenwidth() / scale
        screen_h = self.winfo_screenheight() / scale
        width = int(min(width, screen_w - 60))
        height = int(min(height, screen_h - 110))      # leave room for the taskbar / dock
        x = int((screen_w - width) / 2)
        y = int(max(10, (screen_h - height) / 2 - 30))
        self.geometry(f"{width}x{height}+{x}+{y}")

    def _build_header(self):
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, columnspan=2, sticky="ew", padx=28, pady=(22, 14))

        ctk.CTkLabel(header, text=APP_NAME, font=(FONT, 26, "bold"), text_color=TEXT) \
            .pack(anchor="w")
        ctk.CTkLabel(
            header,
            text="Match Airtrack RFI rows against ASCII sensor pings and build an analyst-ready Excel report",
            font=(FONT, 13), text_color=MUTED,
        ).pack(anchor="w", pady=(2, 0))

    def _build_sidebar(self):
        side = ctk.CTkFrame(self, fg_color=PANEL, corner_radius=16, width=340)
        side.grid(row=1, column=0, sticky="nsw", padx=(28, 14), pady=(0, 28))
        side.grid_propagate(False)
        side.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(side, text="INPUTS", font=(FONT, 12, "bold"), text_color=MUTED) \
            .grid(row=0, column=0, sticky="w", padx=20, pady=(18, 8))

        self.step_gt = StepCard(side, 1, "Airtrack (RFI) file", "Excel or CSV",
                                "Choose file...", self.select_gt)
        self.step_gt.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 10))

        self.step_raw = StepCard(side, 2, "ASCII file(s)", "One or more, merged",
                                 "Choose files...", self.select_raw)
        self.step_raw.grid(row=2, column=0, sticky="ew", padx=16, pady=(0, 10))

        self.step_out = StepCard(side, 3, "Report location", "Optional: next to Airtrack file",
                                 "Save as...", self.select_save_location)
        self.step_out.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 10))

        side.grid_rowconfigure(4, weight=1)

        self.status_label = ctk.CTkLabel(side, text="", font=(FONT, 12), text_color=MUTED,
                                         anchor="w", wraplength=290, justify="left")
        self.status_label.grid(row=5, column=0, sticky="ew", padx=20, pady=(0, 6))

        self.progress = ctk.CTkProgressBar(side, height=8, progress_color=ACCENT, fg_color=BORDER)
        self.progress.set(0)
        self.progress.grid(row=6, column=0, sticky="ew", padx=20, pady=(0, 14))
        self.progress.grid_remove()          # only shown while processing

        buttons = ctk.CTkFrame(side, fg_color="transparent")
        buttons.grid(row=7, column=0, sticky="ew", padx=16, pady=(0, 18))
        buttons.grid_columnconfigure(0, weight=3)
        buttons.grid_columnconfigure(1, weight=1)

        self.process_btn = ctk.CTkButton(
            buttons, text="Process data", height=44, corner_radius=10,
            font=(FONT, 15, "bold"), fg_color=ACCENT, hover_color=ACCENT_HOVER,
            command=self.start_processing,
        )
        self.process_btn.grid(row=0, column=0, sticky="ew", padx=(0, 8))

        self.reset_btn = ctk.CTkButton(
            buttons, text="Reset", height=44, corner_radius=10, font=(FONT, 14),
            fg_color=PANEL_ALT, hover_color=BORDER, text_color=TEXT, command=self.reset_ui,
        )
        self.reset_btn.grid(row=0, column=1, sticky="ew")

    def _build_results(self):
        main = ctk.CTkFrame(self, fg_color=PANEL, corner_radius=16)
        main.grid(row=1, column=1, sticky="nsew", padx=(0, 28), pady=(0, 28))
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(3, weight=1)
        self.main = main

        # title row
        top = ctk.CTkFrame(main, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=20, pady=(18, 4))
        top.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(top, text="RESULTS", font=(FONT, 12, "bold"), text_color=MUTED) \
            .grid(row=0, column=0, sticky="w")

        self.open_folder_btn = ctk.CTkButton(
            top, text="Open folder", width=110, height=32, corner_radius=8, font=(FONT, 13),
            fg_color=PANEL_ALT, hover_color=BORDER, text_color=TEXT,
            command=lambda: open_path(os.path.dirname(self.result.output_file)),
        )
        self.open_folder_btn.grid(row=0, column=1, padx=(0, 8))
        self.open_report_btn = ctk.CTkButton(
            top, text="Open report", width=120, height=32, corner_radius=8, font=(FONT, 13, "bold"),
            fg_color=ACCENT, hover_color=ACCENT_HOVER,
            command=lambda: open_path(self.result.output_file),
        )
        self.open_report_btn.grid(row=0, column=2)

        self.meta_label = ctk.CTkLabel(main, text="", font=(FONT, 12), text_color=MUTED, anchor="w")
        self.meta_label.grid(row=1, column=0, sticky="ew", padx=20, pady=(0, 10))

        # stat tiles
        tiles = ctk.CTkFrame(main, fg_color="transparent")
        tiles.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 12))
        self.tiles = {}
        for i, status in enumerate(STATUS_STYLE):
            tiles.grid_columnconfigure(i, weight=1, uniform="tile")
            tile = StatTile(tiles, status, self.toggle_filter)
            tile.grid(row=0, column=i, sticky="ew", padx=6)
            self.tiles[status] = tile

        # table (or the empty-state message in the same cell)
        self.table_frame = ctk.CTkFrame(main, fg_color=PANEL_ALT, corner_radius=12)
        self.table_frame.grid(row=3, column=0, sticky="nsew", padx=20, pady=(0, 8))
        self.table_frame.grid_columnconfigure(0, weight=1)
        self.table_frame.grid_rowconfigure(0, weight=1)
        self._build_table(self.table_frame)

        self.empty = ctk.CTkFrame(main, fg_color=PANEL_ALT, corner_radius=12)
        self.empty.grid(row=3, column=0, sticky="nsew", padx=20, pady=(0, 8))
        inner = ctk.CTkFrame(self.empty, fg_color="transparent")
        inner.place(relx=0.5, rely=0.5, anchor="center")
        ctk.CTkLabel(inner, text="No report yet", font=(FONT, 18, "bold"), text_color=TEXT).pack()
        ctk.CTkLabel(
            inner,
            text="Choose the Airtrack file and the ASCII file(s), then press Process data.\n"
                 "Each RFI row and its match status will appear here.",
            font=(FONT, 13), text_color=MUTED, justify="center",
        ).pack(pady=(6, 0))

        self.hint_label = ctk.CTkLabel(main, text="", font=(FONT, 12), text_color=MUTED, anchor="w")
        self.hint_label.grid(row=4, column=0, sticky="ew", padx=22, pady=(0, 14))

    def _build_table(self, parent):
        scaling = ctk.ScalingTracker.get_widget_scaling(self)
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "Results.Treeview", background=PANEL_ALT, fieldbackground=PANEL_ALT, foreground=TEXT,
            rowheight=int(30 * scaling), borderwidth=0, font=(FONT, 10),
        )
        style.configure(
            "Results.Treeview.Heading", background=PANEL, foreground=MUTED, relief="flat",
            borderwidth=0, font=(FONT, 10, "bold"), padding=(6, int(6 * scaling)),
        )
        style.map("Results.Treeview.Heading", background=[("active", PANEL)])
        style.map("Results.Treeview", background=[("selected", "#2d4a73")],
                  foreground=[("selected", TEXT)])
        style.layout("Results.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])

        self.tree = ttk.Treeview(parent, style="Results.Treeview", show="headings",
                                 columns=[c[0] for c in TABLE_COLUMNS], selectmode="browse")
        for key, heading, width, anchor in TABLE_COLUMNS:
            self.tree.heading(key, text=heading, anchor=anchor)
            self.tree.column(key, width=int(width * scaling), minwidth=40, anchor=anchor,
                             stretch=(key == "Note"))
        for status, (_, tint) in STATUS_STYLE.items():
            self.tree.tag_configure(status, background=tint)
        self.tree.grid(row=0, column=0, sticky="nsew", padx=(8, 0), pady=8)
        self.tree.bind("<Double-1>", lambda _e: self.result and open_path(self.result.output_file))

        scroll = ctk.CTkScrollbar(parent, command=self.tree.yview)
        scroll.grid(row=0, column=1, sticky="ns", padx=(0, 4), pady=8)
        self.tree.configure(yscrollcommand=scroll.set)

    # ===== STATES =====

    def _show_empty_state(self):
        self.result = None
        self.filter = None
        self.empty.tkraise()
        self.tree.delete(*self.tree.get_children())
        for tile in self.tiles.values():
            tile.set_count(None)
            tile.set_selected(False)
        self.meta_label.configure(text="Results appear here after processing.")
        self.hint_label.configure(text="")
        self.open_report_btn.configure(state="disabled")
        self.open_folder_btn.configure(state="disabled")

    def _show_result(self, result):
        self.result = result
        self.filter = None
        self.table_frame.tkraise()
        for status, tile in self.tiles.items():
            tile.set_count(result.statuses.get(status, 0))
            tile.set_selected(False)
        total = len(result.rows)
        self.meta_label.configure(
            text=f"{total} RFI row(s)  ·  {result.sheets} flight sheet(s)  ·  "
                 f"saved as {os.path.basename(result.output_file)}"
        )
        self.open_report_btn.configure(state="normal")
        self.open_folder_btn.configure(state="normal")
        self._fill_table()

    def _fill_table(self):
        self.tree.delete(*self.tree.get_children())
        rows = [r for r in self.result.rows if self.filter in (None, r["Status"])]
        for row in rows:
            values = [fmt(row.get(key)) for key, *_ in TABLE_COLUMNS]
            if row.get("Coverage %") is not None:
                values[[c[0] for c in TABLE_COLUMNS].index("Coverage %")] += " %"
            self.tree.insert("", "end", values=values, tags=(row["Status"],))
        shown = f"Showing {len(rows)} of {len(self.result.rows)}"
        if self.filter:
            shown += f"  ·  filtered to “{self.filter}” (click the tile again to show all)"
        else:
            shown += "  ·  click a tile to filter  ·  double-click a row to open the report"
        self.hint_label.configure(text=shown)

    def toggle_filter(self, status):
        if not self.result:
            return
        self.filter = None if self.filter == status else status
        for s, tile in self.tiles.items():
            tile.set_selected(s == self.filter)
        self._fill_table()

    def _set_inputs_enabled(self, enabled):
        for step in (self.step_gt, self.step_raw, self.step_out):
            step.set_enabled(enabled)
        self.reset_btn.configure(state="normal" if enabled else "disabled")

    # ===== FILE SELECT =====

    def select_gt(self):
        file = filedialog.askopenfilename(filetypes=REF_FILETYPES)
        if file and (is_excel(file) or file.lower().endswith(".csv")):
            self.gt_file = file
            self.step_gt.set_value(shorten_name(file), True)
            if not self.output_file:
                self.step_out.value.configure(text="RFI_report.xlsx, same folder")
        elif file:
            messagebox.showerror("Invalid file", "Please select an Excel or CSV file")

    def select_raw(self):
        files = filedialog.askopenfilenames(
            title="Select one or more ASCII files (they are merged)",
            filetypes=ASCII_FILETYPES,
        )
        if not files:
            return
        if not all(is_table(f) for f in files):
            messagebox.showerror("Invalid file", "Please select Excel, CSV or ASCII text files")
            return
        self.raw_files = list(files)
        label = shorten_name(files[0]) if len(files) == 1 else f"{len(files)} files (merged)"
        self.step_raw.set_value(label, True)

    def select_save_location(self):
        file = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            initialfile="RFI_report.xlsx",
            filetypes=[("Excel files", "*.xlsx")]
        )
        if file:
            self.output_file = file
            self.step_out.set_value(shorten_name(file), True)

    # ===== RESET =====

    def reset_ui(self):
        if self.processing:
            messagebox.showwarning("Busy", "Processing in progress!")
            return

        self.gt_file = ""
        self.raw_files = []
        self.output_file = ""

        for step in (self.step_gt, self.step_raw, self.step_out):
            step.reset()

        self.progress.set(0)
        self.progress.grid_remove()
        self.status_label.configure(text="", text_color=MUTED)
        self.process_btn.configure(state="normal", text="Process data")
        self._show_empty_state()

    # ===== PROCESS START =====

    def start_processing(self):
        if self.processing:
            return

        if not self.gt_file or not self.raw_files:
            messagebox.showerror("Missing input", "Please choose the Airtrack file and the ASCII file(s)")
            return

        output = self.output_file or os.path.join(os.path.dirname(self.gt_file), "RFI_report.xlsx")

        self.processing = True
        self._set_inputs_enabled(False)
        self.process_btn.configure(state="disabled", text="Processing...")
        self.progress.set(0)
        self.progress.grid()
        self.status_label.configure(text="Starting...", text_color=MUTED)

        threading.Thread(target=self.run, args=(output,), daemon=True).start()

    # ===== RUN ENGINE =====

    def run(self, output):
        # Tk is not thread-safe: every UI change is handed to the main loop via after()
        def progress(fraction, message):
            self.after(0, self.on_progress, fraction, message)

        try:
            result = process_files(self.gt_file, self.raw_files, output, progress=progress)
            self.after(0, self.on_success, result)
        except Exception as e:
            self.after(0, self.on_error, str(e))

    def on_progress(self, fraction, message):
        self.progress.set(fraction)
        self.status_label.configure(text=message)

    def on_success(self, result):
        self.progress.set(1)
        self.status_label.configure(text="Report saved.", text_color=STATUS_STYLE["Found"][0])
        self.finish()
        self._show_result(result)

    def on_error(self, message):
        self.progress.grid_remove()
        self.status_label.configure(text="Processing failed. See the message for details.",
                                    text_color=STATUS_STYLE["Not found"][0])
        self.finish()
        messagebox.showerror("Processing Error", message)

    def finish(self):
        self.processing = False
        self._set_inputs_enabled(True)
        self.process_btn.configure(state="normal", text="Process data")


if __name__ == "__main__":
    app = App()
    app.reset_ui()
    app.mainloop()
