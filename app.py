"""
app.py - the branch report consolidator (desktop app). Ships with two example setups: Kopi & Co (a café chain)
and GreenBasket (a mini-mart chain).

    python app.py              open on the café example week
    python app.py <folder>     open on your own data folder
    python app.py --selftest   validate both examples, build every output, the tracker and email drafts,
                               write selftest.txt, exit
                               (used by the release build to prove the packaged .exe works)

Pick the folder HQ collected this week's outlet files in, pick the week, press Validate. The app checks
every file against the 26 rules in config.yaml, shows each outlet's status and every exception, and writes
the exceptions report to Excel. Thresholds can be changed on the Settings tab; every run is logged.

Why tkinter: it ships with Python, so the app runs on any HQ PC with nothing extra to install.
Why a worker thread: validating 40 files takes a few seconds, and doing it on the window's own thread
would freeze the window. The worker only sends messages through a queue; the window reads the queue
every 100 ms and is the only thing that touches the widgets (tkinter is not thread-safe).
"""

from __future__ import annotations

import datetime as dt
import logging
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import generate_data
import gui_logic
import mailer
import outputs
import template
import validate

APP_TITLE = f"Branch Report Consolidator v{validate.APP_VERSION}"
EXAMPLES = [("Kopi & Co: café chain, 40 outlets (stock take and incidents)", "sample_input"),
            ("GreenBasket: mini-mart chain, 24 stores (wastage and hours)", "minimart_input")]
STATUS_COLOURS = {"OK": "#d9f0d6", "Provisional": "#fbe3b8", "Blocking": "#f6c9c4"}
SEVERITY_COLOURS = {"Blocking": "#f6c9c4", "Held for review": "#fbe3b8", "Warning": "#fff3c4"}
MARK_CELL, MARK_ROW = "#e8574a", "#fdf0d5"         # the issue viewer: the bad cell, and the rest of its row


class QueueLogHandler(logging.Handler):
    """Sends log records to the window through the queue (never touches widgets from a thread).

    Why: the run happens in a background thread, and tkinter widgets may only be changed from the main thread.
    """

    def __init__(self, q: queue.Queue):
        """Keep the queue and set a short time-stamped format for the Log tab. The full date is in the log file."""
        super().__init__()
        self.q = q
        self.setFormatter(logging.Formatter("%(asctime)s  %(levelname)-7s %(message)s", "%H:%M:%S"))

    def emit(self, record):
        """Put the formatted record on the queue. tkinter isn't thread-safe, so a background run must never touch a
        widget directly. The window reads the queue in _poll.
        """
        self.q.put(("log", self.format(record), record.levelno))


def open_path(path: Path) -> None:
    """Open a file or folder with the computer's default program (Excel for .xlsx).

    Why the platform split: Windows, Mac and Linux each have their own way to open a file with its default
    program.
    """
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa: S606 - opening the user's own report
    else:
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(path)])


def open_at_cell(path: Path, sheet: str | None, cell: str | None) -> None:
    """Open a workbook in Excel on the given sheet and cell (Windows, through Excel's own automation, which
    pywin32 already provides for Outlook). Anywhere else, or if that fails, just open the file."""
    if sys.platform.startswith("win") and sheet:
        try:
            import win32com.client
            xl = win32com.client.Dispatch("Excel.Application")
            xl.Visible = True
            wb = xl.Workbooks.Open(str(Path(path).resolve()), ReadOnly=True)   # look, don't change
            ws = wb.Worksheets(sheet)
            ws.Activate()
            if cell:
                ws.Range(cell).Select()
            return
        except Exception:
            logging.getLogger("kopi").info("Excel automation unavailable; opening %s normally", Path(path).name)
    open_path(path)


class App(tk.Tk):
    """The HQ window. Everything slow (validation, rebuilding outputs, emailing, generating data) runs in a
    background thread and reports through a queue. The window therefore never freezes, and only _poll updates
    widgets. The App holds the current run (self.validator) and shows it in tabs: Summary, Outlet status,
    Exceptions with the issue viewer, Follow-up, Unusual patterns, Settings and Log. The App decides nothing
    about the data itself: it calls gui_logic, which can be tested without a window.
    """
    def __init__(self, folder: Path | None = None):
        """Set up the window, the message queue and the state, build the tabs, attach the Log tab to the app's
        logger, and open the given folder (or the built-in example), so a first-time user sees a working week
        straight away. Checks for changed inputs start three seconds after opening.
        """
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1180x800")
        self.minsize(980, 620)
        self.q: queue.Queue = queue.Queue()
        self.busy = False
        self.validator = None
        self.report = None

        # No folder given: open on the bundled example week, so a first-time user sees results at once
        example = validate.HERE / "examples" / "sample_input"
        self.showing_example = folder is None and example.is_dir()
        base = Path(folder) if folder else (example if self.showing_example else Path.cwd())
        self.folder = tk.StringVar(value=str(base))
        self.out_dir = tk.StringVar(value=str(base / "reports"))
        self.week = tk.StringVar()
        self.status = tk.StringVar(value=(
            "Showing the example week: press Validate to try it. Choose your own folder to use your data."
            if self.showing_example else "Choose the folder with this week's outlet files, then press Validate."))

        log = logging.getLogger("kopi")
        log.setLevel(logging.INFO)
        self.log_handler = QueueLogHandler(self.q)
        log.addHandler(self.log_handler)
        self.log_file = gui_logic.setup_file_logging(validate.HERE / "logs")

        self._style()
        self._build()
        self.refresh_inputs()
        self.bind("<Control-r>", lambda e: self.run_validation())
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(100, self._poll)
        self.after(3000, self._watch_inputs)

    # ---------- layout: the window and its tabs, in the order of HQ's weekly job ----------
    def _style(self):
        """One look for the whole app: the 'clam' theme where available (consistent on Windows, Mac and Linux),
        large figures on the summary tiles, and a bold Validate button so the main action is obvious.
        """
        s = ttk.Style(self)
        if "clam" in s.theme_names():
            s.theme_use("clam")
        s.configure("Title.TLabel", font=("Segoe UI", 14, "bold"))
        s.configure("Tile.TLabel", font=("Segoe UI", 20, "bold"))
        s.configure("TileCaption.TLabel", foreground="#555")
        s.configure("Accent.TButton", font=("Segoe UI", 10, "bold"))
        s.configure("Treeview", rowheight=24)
        s.configure("Horizontal.TProgressbar", background="#2e7d32", troughcolor="#e8e8e8")

    def _build(self):
        """The top bar (folder, week, output folder, Validate, the Open buttons and the freshness line), the
        progress bar and the tabs. The order follows the weekly job: choose the week, validate, review, open the
        outputs.
        """
        top = ttk.Frame(self, padding=(12, 10, 12, 4))
        top.pack(fill="x")
        self.title_var = tk.StringVar(value=APP_TITLE)
        ttk.Label(top, textvariable=self.title_var, style="Title.TLabel").grid(row=0, column=0, columnspan=4,
                                                                               sticky="w")
        ex = ttk.Menubutton(top, text="Open an example")
        menu = tk.Menu(ex, tearoff=False)
        for label, sub in EXAMPLES:
            menu.add_command(label=label, command=lambda sub=sub: self.open_example(sub))
        ex["menu"] = menu
        ex.grid(row=0, column=4, sticky="e", padx=4)
        ttk.Button(top, text="Make blank template...", command=self.make_template).grid(row=0, column=5, sticky="ew")

        ttk.Label(top, text="Input folder").grid(row=1, column=0, sticky="w", pady=(8, 2))
        ttk.Entry(top, textvariable=self.folder, width=70).grid(row=1, column=1, columnspan=3, sticky="we", pady=(8, 2))
        ttk.Button(top, text="Browse...", command=self.choose_folder).grid(row=1, column=4, padx=4, pady=(8, 2))
        ttk.Button(top, text="Generate sample data...", command=self.open_generator).grid(row=1, column=5, sticky="ew", pady=(8, 2))

        ttk.Label(top, text="Week ending (Sunday)").grid(row=2, column=0, sticky="w", pady=2)
        self.week_box = ttk.Combobox(top, textvariable=self.week, width=14)
        self.week_box.grid(row=2, column=1, sticky="w", pady=2)
        ttk.Label(top, text="Reports to").grid(row=2, column=2, sticky="e", padx=(12, 4))
        ttk.Entry(top, textvariable=self.out_dir, width=40).grid(row=2, column=3, sticky="we", pady=2)
        ttk.Button(top, text="Browse...", command=self.choose_out_dir).grid(row=2, column=4, padx=4, pady=2)
        # right-hand column: the three app-level buttons stacked, same width
        ttk.Button(top, text="About / verify", command=self.show_about).grid(row=2, column=5, sticky="ew", pady=2)
        top.columnconfigure(3, weight=1)

        self.inputs_label = ttk.Label(top, text="", foreground="#444")
        self.inputs_label.grid(row=3, column=0, columnspan=6, sticky="w", pady=(4, 0))

        actions = ttk.Frame(self, padding=(12, 6))
        actions.pack(fill="x")
        self.run_btn = ttk.Button(actions, text="Validate  (Ctrl+R)", style="Accent.TButton",
                                  command=self.run_validation)
        self.run_btn.pack(side="left")
        self.open_btn = ttk.Button(actions, text="Open exceptions report", command=self.open_report,
                                   state="disabled")
        self.open_btn.pack(side="left", padx=6)
        ttk.Button(actions, text="Open reports folder", command=lambda: self._open(Path(self.out_dir.get()))
                   ).pack(side="left")
        ttk.Separator(actions, orient="vertical").pack(side="left", fill="y", padx=10)
        # Outputs: switched on once a validation has run
        self.out_btns = {}
        # Validate builds all of them; a decision, a resent file, new targets or settings rebuild them again,
        # so these buttons only open them (refreshing first if anything changed since the last run)
        for kind, text in (("workbook", "Open workbook"), ("notes", "Open outlet notes"),
                           ("deck", "Open flash deck"), ("all", "Rebuild all")):
            b = ttk.Button(actions, text=text, state="disabled", command=lambda k=kind: self.build(k))
            b.pack(side="left", padx=2)
            self.out_btns[kind] = b
        # Freshness line on its own row, full width, so a long "out of date" reason is never cut off
        fresh = ttk.Frame(self, padding=(12, 0, 12, 4))
        fresh.pack(fill="x")
        self.fresh_var = tk.StringVar(value="")
        self.fresh_label = ttk.Label(fresh, textvariable=self.fresh_var, foreground="#2E7D32")
        self.fresh_label.pack(side="left")

        prog = ttk.Frame(self, padding=(12, 0))
        prog.pack(fill="x")
        self.progress = ttk.Progressbar(prog, mode="determinate")
        self.progress.pack(fill="x")

        # status line first, at the bottom, so a small screen squeezes the tabs rather than hiding it
        ttk.Label(self, textvariable=self.status, relief="sunken", anchor="w", padding=(8, 3)).pack(side="bottom", fill="x")
        self.tabs = ttk.Notebook(self, padding=(12, 6))
        self.tabs.pack(fill="both", expand=True)
        self._build_summary()
        self._build_status()
        self._build_exceptions()
        self._build_followup()
        self._build_patterns()
        self._build_settings()
        self._build_log()

    def _build_summary(self):
        """Summary tab: eight tiles covering who reported, statuses, escalations, wastage and productivity. The
        first question each week is 'is the data complete and can we trust it?', so status counts come before
        performance.
        """
        f = ttk.Frame(self.tabs, padding=12)
        self.tabs.add(f, text="Summary")
        self.tiles = {}
        specs = [("files", "Outlets that sent a file"), ("missing", "Outlets with no file"), ("ok", "OK"),
                 ("prov", "Provisional"), ("block", "Blocking"), ("escal", "Escalations to area managers"),
                 ("waste", "Chain wastage, % of sales"), ("splh", "Median sales per labour hour (S$)")]
        for i, (key, caption) in enumerate(specs):
            box = ttk.Frame(f, padding=10, relief="groove")
            box.grid(row=i // 4, column=i % 4, sticky="nsew", padx=6, pady=6)
            self.tiles[key] = ttk.Label(box, text="-", style="Tile.TLabel")
            self.tiles[key].pack(anchor="w")
            ttk.Label(box, text=caption, style="TileCaption.TLabel").pack(anchor="w")
            f.columnconfigure(i % 4, weight=1)
        self.summary_note = ttk.Label(f, text="Run a validation to see this week's results.", foreground="#555",
                                      wraplength=900, justify="left")
        self.summary_note.grid(row=2, column=0, columnspan=4, sticky="w", padx=6, pady=(12, 0))

    def _tree(self, parent, columns, widths):
        """A sortable table with scrollbars, used by every list in the app. Clicking a header sorts by it, and the
        wide text columns stretch.
        """
        frame = ttk.Frame(parent)
        frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(frame, columns=columns, show="headings", selectmode="browse")
        for c, w in zip(columns, widths):
            tree.heading(c, text=c, command=lambda c=c: self._sort(tree, c, False))
            tree.column(c, width=w, anchor="w", stretch=c in ("Detail", "File"))
        ys = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        xs = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        return tree

    def _build_status(self):
        """Outlet status tab: one row per outlet with its status and KPIs, a status filter and a find box.
        Double-clicking an outlet jumps to its exceptions, so 'why is KC34 provisional?' is one click away.
        """
        f = ttk.Frame(self.tabs, padding=8)
        self.tabs.add(f, text="Outlet status")
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(0, 6))
        ttk.Label(bar, text="Show").pack(side="left")
        self.status_filter = tk.StringVar(value="All")
        box = ttk.Combobox(bar, textvariable=self.status_filter, values=["All", "OK", "Provisional", "Blocking"],
                           width=12, state="readonly")
        box.pack(side="left", padx=6)
        box.bind("<<ComboboxSelected>>", lambda e: self.fill_status())
        ttk.Label(bar, text="Find").pack(side="left", padx=(8, 0))
        self.status_text = tk.StringVar()
        ttk.Entry(bar, textvariable=self.status_text, width=12).pack(side="left", padx=4)
        self.status_text.trace_add("write", lambda *a: self.fill_status())
        ttk.Button(bar, text="View this outlet's issues", command=self.show_outlet_exceptions
                   ).pack(side="left", padx=8)
        ttk.Label(bar, text="or double-click an outlet (Enter works too).", foreground="#666").pack(side="left")
        legend = ttk.Frame(f)
        legend.pack(fill="x", pady=(0, 6))
        for st, meaning in (("OK", "counted, nothing to fix"),
                            ("Provisional", "counted, but held rows wait for an HQ decision"),
                            ("Blocking", "left out until the outlet sends a corrected file")):
            tk.Label(legend, text=f"  {st}  ", background=STATUS_COLOURS[st], font=("Segoe UI", 9, "bold")
                     ).pack(side="left")
            ttk.Label(legend, text=meaning, foreground="#444").pack(side="left", padx=(4, 16))
        self.status_tree = self._tree(f, ["Outlet"], [80])
        self.status_tree.bind("<Double-1>", self.show_outlet_exceptions)
        self.status_tree.bind("<Return>", self.show_outlet_exceptions)

    def _build_exceptions(self):
        """Exceptions tab: filters by severity, rule, outlet and free text, the list of findings, and the issue
        viewer below it. The viewer shows the branch's actual rows with the problem cells marked, plus Accept,
        Reject and Clear for held rows. HQ can judge every finding on its evidence without opening files.
        """
        f = ttk.Frame(self.tabs, padding=8)
        self.tabs.add(f, text="Exceptions")
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(0, 6))
        self.ex_sev, self.ex_err, self.ex_outlet = (tk.StringVar(value="All") for _ in range(3))
        self.ex_text = tk.StringVar()
        for label, var, width in (("Severity", self.ex_sev, 15), ("Error", self.ex_err, 28), ("Outlet", self.ex_outlet, 7)):
            ttk.Label(bar, text=label).pack(side="left")
            box = ttk.Combobox(bar, textvariable=var, width=width, state="readonly", values=["All"])
            box.pack(side="left", padx=(4, 12))
            box.bind("<<ComboboxSelected>>", lambda e: self.fill_exceptions())
            setattr(self, f"_box_{label.lower()}", box)
        ttk.Label(bar, text="Search").pack(side="left")
        e = ttk.Entry(bar, textvariable=self.ex_text, width=16)
        e.pack(side="left", padx=4)
        self.ex_text.trace_add("write", lambda *a: self.fill_exceptions())
        ttk.Button(bar, text="Clear filters", command=self.clear_filters).pack(side="left", padx=8)
        self.ex_count = ttk.Label(bar, text="", foreground="#666")
        self.ex_count.pack(side="right")
        cols = ["Outlet", "Sheet", "Row", "#", "Error", "Severity", "HQ decision", "Detail"]
        panes = ttk.PanedWindow(f, orient="vertical")
        panes.pack(fill="both", expand=True)
        top_part = ttk.Frame(panes)
        panes.add(top_part, weight=1)
        self.ex_tree = self._tree(top_part, cols, [60, 100, 45, 35, 260, 110, 120, 430])
        self.ex_tree.configure(height=6)
        for sev, colour in SEVERITY_COLOURS.items():
            self.ex_tree.tag_configure(sev, background=colour)
        self.ex_tree.bind("<<TreeviewSelect>>", lambda e: self.show_issue())
        self.ex_tree.bind("<Return>", lambda e: self.open_issue_in_excel())
        self._ex_items: dict = {}
        viewer = ttk.Frame(panes, padding=(0, 6, 0, 0))
        panes.add(viewer, weight=0)
        self._build_viewer(viewer)

    # ---------- issue viewer: judge each finding on the branch's own rows, and decide held rows ----------
    def _build_viewer(self, f):
        """Below the exceptions list: the selected issue in the outlet's own sheet, the bad cell marked, what
        to do about it, and (for a held row) HQ's Accept / Reject. Read-only: the outlet's file is never changed."""
        head = ttk.Frame(f)
        head.pack(fill="x")
        self.iv_title = ttk.Label(head, text="Select an issue above to see it in the outlet's file (arrow keys move).",
                                  font=("Segoe UI", 10, "bold"))
        self.iv_title.pack(side="left")
        ttk.Button(head, text="Next issue  \u25b6", command=lambda: self.step_issue(1)).pack(side="right")
        ttk.Button(head, text="\u25c0  Previous issue", command=lambda: self.step_issue(-1)).pack(side="right", padx=4)
        self.iv_excel = ttk.Button(head, text="Open in Excel at this cell", state="disabled",
                                   command=self.open_issue_in_excel)
        self.iv_excel.pack(side="right", padx=8)
        line = ttk.Frame(f)
        line.pack(fill="x", pady=(4, 0))
        self.iv_rule = tk.Label(line, text="", anchor="w", font=("Segoe UI", 9, "bold"), padx=6, pady=2)
        self.iv_rule.pack(side="left")
        self.iv_detail = ttk.Label(line, text="", wraplength=760, justify="left")
        self.iv_detail.pack(side="left", padx=8)
        self.iv_fix = ttk.Label(f, text="", wraplength=1100, justify="left", foreground="#1f4e79")
        self.iv_fix.pack(fill="x", pady=(2, 4))

        grid_box = ttk.Frame(f, relief="solid", borderwidth=1)
        grid_box.pack(fill="both", expand=True)
        self.iv_canvas = tk.Canvas(grid_box, height=140, background="white", highlightthickness=0)
        ys = ttk.Scrollbar(grid_box, orient="vertical", command=self.iv_canvas.yview)
        xs = ttk.Scrollbar(grid_box, orient="horizontal", command=self.iv_canvas.xview)
        self.iv_canvas.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        self.iv_canvas.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        grid_box.rowconfigure(0, weight=1)
        grid_box.columnconfigure(0, weight=1)
        self.iv_grid = tk.Frame(self.iv_canvas, background="white")
        self.iv_canvas.create_window(0, 0, window=self.iv_grid, anchor="nw")
        self.iv_grid.bind("<Configure>", lambda e: self.iv_canvas.configure(scrollregion=self.iv_canvas.bbox("all")))

        act = ttk.Frame(f)
        act.pack(fill="x", pady=(6, 0))
        ttk.Label(act, text="HQ decision on this held row:").pack(side="left")
        self.iv_accept = ttk.Button(act, text="Accept (count it as entered)", state="disabled",
                                    command=lambda: self.decide("Accept"))
        self.iv_accept.pack(side="left", padx=4)
        self.iv_reject = ttk.Button(act, text="Reject (leave it out)", state="disabled",
                                    command=lambda: self.decide("Reject"))
        self.iv_reject.pack(side="left", padx=4)
        self.iv_clear = ttk.Button(act, text="Clear decision", state="disabled", command=lambda: self.decide(""))
        self.iv_clear.pack(side="left", padx=4)
        self.iv_state = ttk.Label(act, text="", foreground="#555", wraplength=620, justify="left")
        self.iv_state.pack(side="left", padx=10)
        self.iv_current = None

    def selected_issue(self):
        """The finding selected in the Exceptions list, or None."""
        sel = self.ex_tree.selection()
        return self._ex_items.get(sel[0]) if sel else None

    def show_issue(self):
        """Show the selected finding in the viewer: rule, detail, fix and the surrounding rows with the problem
        cells highlighted. Accept and Reject are enabled only for held rows, because only those wait for an HQ
        decision. Blocking and warning findings are fixed by the branch, not decided by HQ.
        """
        e = self.selected_issue()
        self.iv_current = None
        for w in self.iv_grid.winfo_children():
            w.destroy()
        for b in (self.iv_accept, self.iv_reject, self.iv_clear, self.iv_excel):
            b.configure(state="disabled")
        if e is None or not self.validator:
            self.iv_title.configure(text="Select an issue above to see it in the outlet's file (arrow keys move).")
            for w in (self.iv_rule, self.iv_detail, self.iv_fix, self.iv_state):
                w.configure(text="")
            self.iv_rule.configure(background=self.cget("background"))
            return
        iv = gui_logic.issue_view(self.validator, e, context=2)
        self.iv_current = (e, iv)
        self.iv_title.configure(text=iv.title)
        self.iv_rule.configure(text=iv.rule, background=SEVERITY_COLOURS.get(e.severity, "#eeeeee"))
        self.iv_detail.configure(text=f"Found: {iv.detail}")
        self.iv_fix.configure(text=f"What to do: {iv.fix}" if iv.fix else "")
        if iv.header:
            self._draw_grid(iv)
        else:
            tk.Label(self.iv_grid, background="white", foreground="#555", justify="left", padx=8, pady=8,
                     text=("This issue is about the whole file, not one cell, so there is no row to show."
                           if e.row is None else "The row couldn't be read from the file (see the Log tab).")
                     ).grid(row=0, column=0, sticky="w")
        if iv.rows or e.file:
            self.iv_excel.configure(state="normal" if _file_path(self.validator, e) else "disabled")
        if iv.decidable and not self.busy:
            self.iv_accept.configure(state="normal")
            self.iv_reject.configure(state="normal")
            self.iv_clear.configure(state="normal" if iv.decision else "disabled")
        state = iv.why_not
        if iv.decidable:
            state = (f"Decision: {iv.decision}" if iv.decision else "No decision yet") + " (logged under your login)"
        self.iv_state.configure(text=state)

    def _draw_grid(self, iv):
        """A small read-only copy of the sheet around the problem row: Excel row numbers and column letters,
        the problem row shaded and the cell(s) the rule is about in red."""
        g = self.iv_grid
        font, bold = ("Segoe UI", 9), ("Segoe UI", 9, "bold")
        cell = dict(borderwidth=1, relief="solid", padx=6, pady=2, anchor="w", font=font)
        tk.Label(g, text="", background="#e8e8e8", **cell).grid(row=0, column=0, sticky="nsew")
        for j, h in enumerate(iv.header):
            hot = j in iv.problem_cols
            tk.Label(g, text=f"{gui_logic._col_letter(j)}  {h}", background="#f4b6b0" if hot else "#e8e8e8",
                     **{**cell, "font": bold}).grid(row=0, column=j + 1, sticky="nsew")
        for i, (excel_row, vals) in enumerate(iv.rows, 1):
            target = excel_row == iv.target_row
            tk.Label(g, text=str(excel_row), background="#e8e8e8", **{**cell, "font": bold if target else font}
                     ).grid(row=i, column=0, sticky="nsew")
            for j, val in enumerate(vals + [""] * (len(iv.header) - len(vals))):
                bg, fg, fnt = "white", "#222", font
                if target:
                    bg, fnt = MARK_ROW, bold
                    if j in iv.problem_cols:
                        bg, fg = MARK_CELL, "white"
                        val = val if val != "" else "(blank)"
                tk.Label(g, text=val, background=bg, foreground=fg, **{**cell, "font": fnt}
                         ).grid(row=i, column=j + 1, sticky="nsew")
        self.iv_canvas.yview_moveto(0)                     # header and problem row in view

    def step_issue(self, step: int):
        """Move to the previous or next finding, so HQ can work through a list with the keyboard."""
        items = self.ex_tree.get_children()
        if not items:
            return
        sel = self.ex_tree.selection()
        i = items.index(sel[0]) + step if sel else 0
        i = max(0, min(len(items) - 1, i))
        self.ex_tree.selection_set(items[i])
        self.ex_tree.focus(items[i])
        self.ex_tree.see(items[i])

    def open_issue_in_excel(self):
        """Open the outlet's own file at the problem cell, for when HQ wants to see the whole sheet. Nothing in the
        file is changed.
        """
        if not self.iv_current:
            return
        e, iv = self.iv_current
        path = _file_path(self.validator, e)
        if path is None:
            return
        try:
            open_at_cell(path, iv.sheet if iv.header else None, iv.cell)
        except Exception as ex:
            messagebox.showerror("Couldn't open", f"{path}\n{ex}")

    def decide(self, decision: str):
        """Accept / Reject / clear from the viewer: HQ confirms, then the app records it, re-validates and
        rebuilds every output (workbook, notes, deck, tracker), so nothing downstream lags the decision."""
        if self.busy or not self.iv_current:
            return
        e, iv = self.iv_current
        what = {"Accept": "ACCEPT this row: it will be counted in the totals exactly as the outlet entered it",
                "Reject": "REJECT this row: it will be left out of the totals",
                "": "CLEAR the decision on this row: it goes back to held for review"}[decision]
        if not messagebox.askyesno("Confirm HQ decision", (
                f"{iv.title}\n{iv.rule}\n{iv.detail}\n\n{what}.\n\n"
                f"Recorded under your login ({validate.run_user()}) in the consolidated workbook's Decisions log "
                "and in hq_decisions_log.csv. The workbook, outlet notes, deck and tracker are rebuilt with it. "
                "If the outlet later changes this row, the decision is ignored.\n\nGo ahead?")):
            return
        key = (e.file, e.sheet, e.row, e.error)
        v, out_dir = self.validator, Path(self.out_dir.get())
        self._set_busy(True, "Recording the decision, validating again and rebuilding the outputs...")

        def work():
            """Background step: record HQ's decision, then validate again and rebuild every output
            (gui_logic.record_decision). If a file is open in Office, the decision is refused and nothing is
            changed.
            """
            try:
                v2, path, wb = gui_logic.record_decision(
                    v, out_dir, e, decision, lambda d, n, msg: self.q.put(("progress", d, n, msg)))
                self.q.put(("decided", v2, path, getattr(v2, "follow_up", None), key, decision))
            except PermissionError as ex:
                self.q.put(("refused", str(ex)))
            except Exception as ex:
                logging.getLogger("kopi").error("HQ decision failed:\n%s", traceback.format_exc())
                self.q.put(("failed", f"{type(ex).__name__}: {ex}"))

        threading.Thread(target=work, daemon=True).start()

    def _build_followup(self):
        """Follow-up tab: who to chase today, most overdue first, with deadline, resend date and repeat branches,
        and the Email branches button. This puts the second half of HQ's week, chasing branches, in the same
        place as checking.
        """
        f = ttk.Frame(self.tabs, padding=8)
        self.tabs.add(f, text="Follow-up")
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(0, 6))
        self.fu_label = ttk.Label(bar, text="Validate a week to see which branches to chase.", foreground="#444",
                                  wraplength=720, justify="left")
        self.fu_label.pack(side="left")
        self.tracker_btn = ttk.Button(bar, text="Open tracker", state="disabled",
                                      command=lambda: self._open(self.followup.path))
        self.tracker_btn.pack(side="right")
        self.draft_btn = ttk.Button(bar, text="Email branches", style="Accent.TButton", state="disabled",
                                    command=self.draft_emails)
        self.draft_btn.pack(side="right", padx=6)
        self.targets_btn = ttk.Button(bar, text="Targets sheet...", state="disabled", command=self.make_targets)
        self.targets_btn.pack(side="right", padx=6)
        cols = ["Outlet", "Week", "Status", "Next step", "Overdue (days)", "Issues for the branch", "Manager email"]
        self.fu_tree = self._tree(f, cols, [60, 70, 90, 270, 100, 340, 230])
        for st, colour in {"Missing": "#fbebeb", **STATUS_COLOURS}.items():
            self.fu_tree.tag_configure(st, background=colour)
        self.fu_repeat = ttk.Label(f, text="", foreground="#444", wraplength=1100, justify="left")
        self.fu_repeat.pack(fill="x", pady=(6, 0))
        self.followup = None

    def fill_followup(self, fu):
        """Show the tracker's position after a run. If the tracker file couldn't be updated (for example, open in
        Excel), the tab says so rather than showing old data as current.
        """
        self.followup = fu
        tree = self.fu_tree
        tree.delete(*tree.get_children())
        if fu is None:
            self.fu_label.configure(text="The follow-up tracker couldn't be updated: see the Log tab.")
            return
        c = fu.counts()
        due = f"{fu.deadline:%a %d %b %H:%M}"
        self.fu_label.configure(text=(
            f"Deadline for week ending {fu.week:%d %b}: {due}.  {c['late']} sent late, {c['missing_overdue']} still "
            f"missing past the deadline, {c['resend']} to correct and resend.  {c['open']} open item(s) across all "
            "weeks, most overdue first." + ("" if fu.saved else "  The tracker file is open in Excel, so it wasn't "
                                                                "saved: close it and validate again.")))
        for r in fu.open_items:
            vals = [r["Outlet"], f"{r['Week ending']:%d %b}", r["Status"], r["Next step"],
                    "" if r.get("Overdue (days)") is None else r["Overdue (days)"], r.get("Issues for the branch") or "",
                    r.get("Manager email") or ""]
            tree.insert("", "end", values=vals, tags=(r["Status"],))
        rep = ", ".join(f"{o['Outlet']} ({o['Weeks with a problem']} of {o['Weeks']} weeks)" for o in fu.repeat[:10])
        self.fu_repeat.configure(text=("Repeat branches (late, missing or blocked in 2+ recent weeks: worth a call): "
                                       + rep) if rep else "No repeat branches in recent weeks.")
        self.tracker_btn.configure(state="normal")
        self.draft_btn.configure(state="normal")
        self.targets_btn.configure(state="normal")

    def draft_emails(self):
        """Email branches: first make sure the outputs match the latest inputs, rebuilding if not, so no email
        carries an out-of-date note. Then work out who would be emailed and show HQ before anything is sent.
        """
        if self.busy or not self.validator:
            return
        v, out_dir = self.validator, Path(self.out_dir.get())
        ok, why = gui_logic.outputs_current(v, Path(self.folder.get()), out_dir)
        if not ok:                                   # never email from results or notes that are out of date
            self._set_busy(True, f"Before emailing: {why}. Validating again and rebuilding the outputs...")
            self._start_full_run(Path(self.folder.get()), v.week_end, out_dir, then="email")
            return
        self._set_busy(True, "Preparing emails...")

        def prepare():
            """Background step: work out the emails and which clean ones could go automatically. Nothing is written
            or sent here; HQ confirms first.
            """
            try:
                drafts, sendable = gui_logic.email_plan(v, out_dir)
                self.q.put(("confirm_email", drafts, sendable))
            except Exception as e:
                logging.getLogger("kopi").error("Email drafts failed:\n%s", traceback.format_exc())
                self.q.put(("failed", f"{type(e).__name__}: {e}"))

        threading.Thread(target=prepare, daemon=True).start()

    def _deliver_emails(self, send: bool):
        """Second step, after HQ has seen what would be sent: send the clean ones (if agreed), draft the rest.

        Why two steps: HQ sees the full list first, and an email is only sent after HQ says yes.
        """
        v, out_dir = self.validator, Path(self.out_dir.get())
        self._set_busy(True, "Sending and drafting emails..." if send else "Making email drafts...")

        def work():
            """Background step: send or draft the emails as HQ agreed, then update the tracker, so resend dates run
            from when each branch was actually emailed.
            """
            try:
                mode, drafts, folder = gui_logic.email_drafts(v, out_dir, send=send)
                fu = gui_logic.follow_up(v, Path(self.folder.get()), out_dir)   # resend dates now run from the emails
                self.q.put(("drafted", mode, drafts, folder, fu))
            except Exception as e:
                logging.getLogger("kopi").error("Email drafts failed:\n%s", traceback.format_exc())
                self.q.put(("failed", f"{type(e).__name__}: {e}"))

        threading.Thread(target=work, daemon=True).start()

    def _build_patterns(self):
        """Unusual patterns tab: figures that pass every rule but stand out statistically, each with the question
        to ask. Kept apart from the exceptions because these are prompts, not errors.
        """
        f = ttk.Frame(self.tabs, padding=8)
        self.tabs.add(f, text="Unusual patterns")
        self.pat_label = ttk.Label(f, text="Validate a week to see figures that stand out.", foreground="#444",
                                   wraplength=1100, justify="left")
        self.pat_label.pack(fill="x", pady=(0, 6))
        cols = ["Outlet", "Figure", "This week vs usual", "Compared with", "z", "Question to ask"]
        self.pat_tree = self._tree(f, cols, [70, 230, 300, 170, 50, 520])

    def fill_patterns(self, v):
        """List this run's unusual figures, explaining the threshold used and that they are questions to ask, not
        errors, so nobody treats a statistical flag as a finding against the branch.
        """
        tree = self.pat_tree
        tree.delete(*tree.get_children())
        findings = getattr(v, "findings", None) or []
        th = v.cfg.get("anomaly", {}).get("z_threshold", 3.5)
        self.pat_label.configure(text=(
            f"{len(findings)} figure(s) pass every rule but stand out (modified z-score above {th}), either from the "
            "other branches this week or from the branch's own recent weeks. These are questions to ask, not errors: "
            "nothing here changes a status or a total.") if findings else
            "No branch's figures stand out from the other branches or from its own recent weeks.")
        for x in findings:
            unit = "S$" if x.metric == "splh" else "%"
            show = (lambda n: f"S${n:,.0f}") if unit == "S$" else (lambda n: f"{n:.2f}%")
            tree.insert("", "end", values=[x.outlet, x.label, f"{show(x.value)} vs {show(x.typical)}",
                                           "Other branches" if x.lens == "peers" else "Its own recent weeks",
                                           x.z, x.question])

    def _build_settings(self):
        """Settings tab: thresholds on one page, deadline and emails on another. HQ can change how strict the rules
        are without editing config.yaml by hand. Each field shows which rule it affects.
        """
        outer = ttk.Frame(self.tabs, padding=(8, 8))
        self.tabs.add(outer, text="Settings")
        inner = ttk.Notebook(outer)
        inner.pack(fill="both", expand=True)
        f = ttk.Frame(inner, padding=12)
        inner.add(f, text="Thresholds")
        g = ttk.Frame(inner, padding=12)
        inner.add(g, text="Deadline and emails")
        self._build_submission(g)
        self.rules_var = tk.StringVar()
        ttk.Label(f, textvariable=self.rules_var, font=("Segoe UI", 10, "bold")
                  ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))
        self.th_vars, self.th_entries = {}, {}
        for i, (key, label, lo, hi, help_) in enumerate(gui_logic.THRESHOLDS, 1):
            ttk.Label(f, text=label).grid(row=i, column=0, sticky="w", pady=3)
            var = tk.StringVar()
            e = ttk.Entry(f, textvariable=var, width=10)
            e.grid(row=i, column=1, sticky="w", padx=8)
            self.th_entries[key] = e
            ttk.Label(f, text=f"{help_}  ({lo}-{hi})", foreground="#666").grid(row=i, column=2, sticky="w")
            self.th_vars[key] = var
        row = len(gui_logic.THRESHOLDS) + 1
        btns = ttk.Frame(f)
        btns.grid(row=row, column=0, columnspan=3, sticky="w", pady=12)
        ttk.Button(btns, text="Save thresholds", command=self.save_thresholds).pack(side="left")
        ttk.Button(btns, text="Reload from file", command=self.load_thresholds).pack(side="left", padx=6)
        ttk.Button(btns, text="Open config.yaml", command=lambda: self._open(self.rules_file())).pack(side="left")
        ttk.Label(f, text="Every rule means 'more than': a value exactly on a threshold isn't flagged. Saved "
                          "changes apply from the next run. Allowed values, severities, sheet names and wording are "
                          "also in config.yaml. A data folder with its own config.yaml (like the mini-mart example) "
                          "uses that file; otherwise the app's main config.yaml applies.", foreground="#666", wraplength=820, justify="left"
                  ).grid(row=row + 1, column=0, columnspan=3, sticky="w")
        self.load_thresholds()

    def _build_submission(self, g):
        """The deadline and email settings form: day and time due, days allowed to resend, and the switches for
        emailing clean branches. Generated from gui_logic.SUBMISSION, so the form and the checks can't disagree.
        """
        self.sub_title = tk.StringVar()
        ttk.Label(g, textvariable=self.sub_title, font=("Segoe UI", 10, "bold")
                  ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))
        self.sub_vars = {}
        for i, (key, label, kind, help_) in enumerate(gui_logic.SUBMISSION, 1):
            ttk.Label(g, text=label).grid(row=i, column=0, sticky="w", pady=4)
            if kind == "bool":
                var = tk.BooleanVar()
                w = ttk.Checkbutton(g, variable=var)
            elif kind == "day" or kind.startswith("choice:"):
                var = tk.StringVar()
                values = validate.WEEKDAYS if kind == "day" else kind.split(":", 1)[1].split(",")
                w = ttk.Combobox(g, textvariable=var, values=values, state="readonly", width=14)
            else:
                var = tk.StringVar()
                w = ttk.Entry(g, textvariable=var, width=34 if kind == "text" else 10)
            w.grid(row=i, column=1, sticky="w", padx=8)
            ttk.Label(g, text=help_, foreground="#666").grid(row=i, column=2, sticky="w")
            self.sub_vars[key] = var
        row = len(gui_logic.SUBMISSION) + 1
        btns = ttk.Frame(g)
        btns.grid(row=row, column=0, columnspan=3, sticky="w", pady=12)
        ttk.Button(btns, text="Save deadline and email settings", command=self.save_submission).pack(side="left")
        ttk.Button(btns, text="Reload from file", command=self.load_submission).pack(side="left", padx=6)
        ttk.Label(g, text="The wording of each email (missing file, please resend, entries to correct, all clear) is "
                          "under email: subjects and bodies in config.yaml. Words in {braces}, such as {outlet_name}, "
                          "{week}, {deadline}, {issues} and {resend_by}, are filled in for each branch. Manager emails "
                          "come from the 'Manager email' column of outlet_master.xlsx.",
                  foreground="#666", wraplength=900, justify="left").grid(row=row + 1, column=0, columnspan=3, sticky="w")

    def load_submission(self):
        """Fill the deadline and email form from the active settings file, naming the file so HQ knows which one is
        being edited.
        """
        self.sub_title.set(f"Deadline and emails for {self.rules_file()}")
        try:
            vals = gui_logic.read_submission(Path(self.folder.get()))
        except Exception:
            return
        for k, var in self.sub_vars.items():
            var.set(bool(vals.get(k)) if isinstance(var, tk.BooleanVar) else str(vals.get(k, "")))

    def save_submission(self):
        """Check the deadline and email settings and save them, keeping the old file as a backup. Nothing is saved
        while any value is invalid. Saving re-runs the week, because the deadline decides who is late.
        """
        raw = {k: (str(v.get())) for k, v in self.sub_vars.items()}
        vals, problems = gui_logic.check_submission(raw)
        if problems:
            messagebox.showerror("Settings not saved", "\n".join(problems))
            return
        try:
            gui_logic.save_submission(vals, self.rules_file())
        except Exception as e:
            messagebox.showerror("Settings not saved", f"{type(e).__name__}: {e}")
            return
        self._rerun_after_settings("Deadline and email settings")

    def _build_log(self):
        """Log tab: everything the app does, as it happens, with warnings and errors coloured. HQ can see why
        something happened without opening the log file.
        """
        f = ttk.Frame(self.tabs, padding=8)
        self.tabs.add(f, text="Log")
        self.log_text = tk.Text(f, height=10, wrap="none", font=("Consolas", 9), state="disabled")
        ys = ttk.Scrollbar(f, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=ys.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        ys.pack(side="right", fill="y")
        self.log_text.tag_configure("error", foreground="#b00020")
        self.log_text.tag_configure("warning", foreground="#a15c00")
        self._append_log(f"Logging to {self.log_file}", logging.INFO)

    # ---------- inputs: choose the folder and week, and check every input before a run ----------
    def choose_folder(self):
        """Pick the week's data folder. Reports go to a 'reports' folder inside it by default, so a week's inputs
        and outputs stay together.
        """
        d = filedialog.askdirectory(title="Folder with this week's outlet files", initialdir=self.folder.get())
        if d:
            self.folder.set(d)
            self.out_dir.set(str(Path(d) / "reports"))
            self.refresh_inputs(pick_week=True)

    def choose_out_dir(self):
        """Pick a different folder for the reports, for example a shared drive."""
        d = filedialog.askdirectory(title="Where to save reports", initialdir=self.out_dir.get())
        if d:
            self.out_dir.set(d)

    def refresh_inputs(self, pick_week: bool = False):
        """Re-check the folder. The newest week is filled in only when asked (new folder) or when the box is
        empty - never over something the user typed."""
        folder = Path(self.folder.get())
        checks = gui_logic.check_inputs(folder)
        self.inputs_label.configure(text="   ".join(
            f"{'OK' if c.ok else ('--' if not c.required else 'MISSING')}  {c.label}" for c in checks),
            foreground="#2e7d32" if gui_logic.ready(checks) else "#b00020")
        weeks = gui_logic.available_weeks(folder) if folder.is_dir() else []
        self.week_box.configure(values=[f"{w:%Y-%m-%d}" for w in weeks])
        if weeks and (pick_week or not self.week.get().strip()):
            self.week.set(f"{weeks[0]:%Y-%m-%d}")
        try:
            company = validate.load_config(folder)["company"]
            self.title_var.set(f"{APP_TITLE}  ·  {company}")
            self.title(f"{company} - {APP_TITLE}")
        except Exception:                                    # a broken config.yaml is reported when Validate runs
            pass
        if hasattr(self, "th_vars"):
            self.load_thresholds()
        if hasattr(self, "sub_vars"):
            self.load_submission()
        return checks

    def rules_file(self) -> Path:
        """The settings file in force for the chosen folder: the folder's own config.yaml if it has one, otherwise
        the app's. Each chain can keep its own rules beside its data.
        """
        return validate.config_path(Path(self.folder.get()))

    def open_example(self, sub: str):
        """Switch to one of the ready-made examples shipped with the app, so anyone can try every feature without
        real data.
        """
        folder = validate.HERE / "examples" / sub
        if not folder.is_dir():
            messagebox.showwarning("Example not found", f"{folder} isn't there. Download the full release again.")
            return
        self.folder.set(str(folder))
        self.out_dir.set(str(folder / "reports"))
        self.refresh_inputs(pick_week=True)
        self.status.set(f"Example loaded: {folder.name}. Press Validate.")

    def make_template(self):
        """Make the blank workbook branches fill in, from the active settings, saved where HQ chooses. The template
        and the rules come from the same settings file, so they always match.
        """
        folder = Path(self.folder.get())
        try:
            cfg = validate.load_config(folder)
        except Exception as e:
            messagebox.showerror("Template", f"config.yaml couldn't be read: {e}")
            return
        path = filedialog.asksaveasfilename(
            title="Save the blank template branches will fill in", defaultextension=".xlsx",
            initialfile=template.default_name(cfg), filetypes=[("Excel workbook", "*.xlsx")])
        if not path:
            return
        try:
            out = template.build_template(folder if folder.is_dir() else None, Path(path))
        except PermissionError:
            messagebox.showerror("Template", f"Can't save {Path(path).name}: it is probably open in Excel.")
            return
        except Exception as e:
            logging.getLogger("kopi").error("Template failed:\n%s", traceback.format_exc())
            messagebox.showerror("Template", f"{type(e).__name__}: {e}")
            return
        self.status.set(f"Blank template saved: {out}")
        self._open(out)

    def make_targets(self):
        """targets.xlsx in the data folder: the app's suggestions in grey, HQ's own targets kept.

        Why in the data folder: targets belong to the chain's data, not to the app, so they travel with the
        folder.
        """
        if self.busy or not self.validator:
            return
        v = self.validator
        self._set_busy(True, "Working out suggested targets from the last 8 weeks...")

        def work():
            """Background step: write or refresh targets.xlsx with the app's suggestions in grey. HQ's own targets
            are kept, and the notes are rebuilt once HQ saves the file.
            """
            try:
                import insights
                path = insights.make_targets_sheet(v)
                self.q.put(("built", f"Targets sheet ready: {path}. Grey = suggestion; type HQ's targets "
                                     "next to them and save. The app notices the change and refreshes the notes "
                                     "before anything uses them.", [path]))
            except Exception as e:
                logging.getLogger("kopi").error("Targets sheet failed:\n%s", traceback.format_exc())
                self.q.put(("failed", f"{type(e).__name__}: {e}"))

        threading.Thread(target=work, daemon=True).start()

    # ---------- validation: background runs, the message queue and showing the results ----------
    def run_validation(self):
        """Validate: check the required inputs first, so a missing file gives a clear message rather than a crash,
        then run the full check and build every output in the background.
        """
        if self.busy:
            return
        checks = self.refresh_inputs()
        missing = [f"- {c.label} ({c.detail})" for c in checks if c.required and not c.ok]
        if missing:
            messagebox.showerror("Inputs missing", "The folder is missing:\n" + "\n".join(missing) +
                                 "\n\nChoose another folder, or press 'Generate sample data' to make a test set.")
            return
        try:
            week = gui_logic.parse_week(self.week.get())
        except ValueError as e:
            messagebox.showerror("Week ending", str(e))
            return
        folder, out_dir = Path(self.folder.get()), Path(self.out_dir.get())
        self._set_busy(True, f"Validating week ending {week:%d %b %Y} and building the outputs...")
        self._start_full_run(folder, week, out_dir)

    def _start_full_run(self, folder: Path, week, out_dir: Path, then=None):
        """Validate and rebuild every output in one step (gui_logic.full_run), on the worker thread.
        `then`: what to do once the results are on screen ("email", or an output kind to open)."""
        def work():
            """Background step: validate and build every output in one go (gui_logic.full_run). Afterwards the app
            may continue with an action that asked for fresh outputs, such as emailing or opening a file. If an
            output is open in Office, nothing is changed and HQ is told which file to close.
            """
            try:
                v, path, fu = gui_logic.full_run(
                    folder, week, out_dir, lambda d, n, msg: self.q.put(("progress", d, n, msg)))
                self.q.put(("validated", v, path, fu, then))
            except PermissionError as e:
                self.q.put(("refused", str(e)))
            except Exception as e:  # shown to the user, logged in full
                logging.getLogger("kopi").error("Validation failed:\n%s", traceback.format_exc())
                self.q.put(("failed", f"{type(e).__name__}: {e}"))

        threading.Thread(target=work, daemon=True).start()

    def _set_busy(self, busy: bool, msg: str = ""):
        """Lock or unlock the controls while work runs in the background. Validate, the output buttons and
        Accept/Reject are disabled, so nothing can be started twice or acted on half-built results.
        """
        self.busy = busy
        self.run_btn.configure(state="disabled" if busy else "normal")
        for b in getattr(self, "out_btns", {}).values():
            b.configure(state="disabled" if busy or not self.validator else "normal")
        self.configure(cursor="watch" if busy else "")
        if busy:
            for b in (getattr(self, n, None) for n in ("iv_accept", "iv_reject", "iv_clear")):
                if b is not None:
                    b.configure(state="disabled")
        elif getattr(self, "iv_current", None):
            self.show_issue()                                # re-enables Accept / Reject where they apply
        if msg:
            self.status.set(msg)
        if busy:
            self.progress.configure(value=0, maximum=1)

    def _poll(self):
        """Read the worker's messages. Only this method changes widgets after a run starts.

        Why one place: every widget change after a run starts happens here, so the window is never updated from
        two threads at once.
        """
        try:
            while True:
                msg = self.q.get_nowait()
                kind = msg[0]
                if kind == "log":
                    self._append_log(msg[1], msg[2])
                elif kind == "progress":
                    _, done, total, text = msg
                    self.progress.configure(maximum=max(total, 1), value=done)
                    self.status.set(text)
                elif kind == "validated":
                    then = msg[4] if len(msg) > 4 else None
                    self._show_results(msg[1], msg[2], keep_filters=then is not None)
                    self.fill_followup(msg[3])
                    self.fill_patterns(msg[1])
                    self._mark_fresh()
                    if then == "email":
                        self.draft_emails()
                    elif then in ("workbook", "notes", "deck"):
                        self._open(self._output_path(then))
                elif kind == "decided":
                    _, v2, path, fu, key, decision = msg
                    self._show_results(v2, path, keep_filters=True)
                    self.fill_followup(fu)
                    self.fill_patterns(v2)
                    self.select_issue(key)
                    e = next((x for x in v2.exceptions if (x.file, x.sheet, x.row, x.error) == key), None)
                    outcome = (e.resolution if e and e.resolution else
                               ("Decision cleared" if not decision else "Decision recorded"))
                    self._mark_fresh()
                    self.status.set(f"{key[0]} {key[1]} row {key[2]}: {outcome}. Totals, the workbook, every outlet "
                                    "note, the deck and the tracker are updated.")
                    outlet = e.outlet if e else ""
                    if outlet and outlet in mailer.emailed_this_week(Path(self.out_dir.get()), v2.week_end):
                        # its email was made before this decision: offer the updated one now (HQ still confirms
                        # any sending; the earlier draft is replaced, so the old note can't go out by mistake)
                        if messagebox.askyesno("Update this outlet's email?", (
                                f"{outlet}'s email for this week was made before this decision, so it carries the "
                                "old note.\n\nMake the emails again now? The earlier draft is replaced (kept on "
                                "record) and you confirm anything that would be sent.")):
                            self.draft_emails()
                        else:
                            self.status.set(self.status.get() + f" {outlet}'s earlier email draft is out of date: "
                                            "press Email branches (Follow-up tab) before sending it.")
                elif kind == "refused":
                    self._set_busy(False, "Nothing changed: an output is open in Office.")
                    messagebox.showwarning("Close the file first", msg[1])
                    self.show_issue()
                elif kind == "confirm_email":
                    _, drafts, sendable = msg
                    review = len(drafts) - len(sendable)
                    if not drafts:
                        self._set_busy(False, "No branch needs an email this week.")
                        messagebox.showinfo("Emails", "No branch needs an email this week.")
                    elif sendable:
                        names = ", ".join(d.outlet for d in sendable)
                        ok = messagebox.askyesno("Send emails to clean branches?", (
                            f"{len(sendable)} branch(es) have nothing to fix: {names}.\n\n"
                            f"Send their acknowledgement and note now through Outlook?\n\n"
                            f"The other {review} email(s) need your review and will be saved as Outlook drafts. "
                            "Every email is recorded in email_log.csv.\n\nNo = save all of them as drafts."))
                        self._deliver_emails(send=ok)
                    else:
                        self._deliver_emails(send=False)
                elif kind == "drafted":
                    _, mode, drafts, folder, fu = msg
                    self.fill_followup(fu)
                    sent = [d for d in drafts if d.sent]
                    held = [d for d in drafts if not d.sent]
                    clean_held = [d for d in held if d.kind == "ok"]
                    why = ""
                    if clean_held:
                        reasons = sorted({d.note for d in clean_held if d.note})
                        why = (f"\n\n{len(clean_held)} clean branch email(s) were drafted, not sent: "
                               + "; ".join(reasons) + ".")
                    if not drafts:
                        self._set_busy(False, "No branch needs an email this week.")
                        messagebox.showinfo("Emails", "No branch needs an email this week (or they were already sent).")
                    elif mode == "outlook":
                        self._set_busy(False, f"{len(sent)} sent, {len(held)} drafts in Outlook.")
                        messagebox.showinfo("Emails", f"{len(sent)} email(s) sent to clean branches.\n"
                                            f"{len(held)} draft(s) are in your Outlook Drafts folder: check each one, "
                                            "then press Send." + why)
                    else:
                        self._set_busy(False, f"{len(drafts)} email drafts written to {folder}")
                        messagebox.showinfo("Emails", f"{len(drafts)} drafts written to\n{folder}\n\nDouble-click "
                                            "one to open it in your mail program, check it, then press Send." + why)
                        self._open(folder)
                elif kind == "built":
                    self._set_busy(False, msg[1])
                    for p in msg[2]:
                        self._open(p)
                elif kind == "generated":
                    self._set_busy(False, msg[2])
                    self.folder.set(str(msg[1]))
                    self.out_dir.set(str(Path(msg[1]) / "reports"))
                    self.refresh_inputs(pick_week=True)
                    messagebox.showinfo("Sample data", msg[2])
                elif kind == "failed":
                    self._set_busy(False, "Run failed - see the Log tab.")
                    messagebox.showerror("Something went wrong", msg[1] + "\n\nThe full details are on the Log tab "
                                         f"and in {self.log_file.name}.")
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _show_results(self, v, path, keep_filters: bool = False):
        """Show a finished run in every tab: tiles, statuses, exceptions, patterns and follow-up, plus a status
        line with the run ID and how many HQ decisions were applied. The run ID on screen matches the one in the
        workbook and the logs.
        """
        self.validator, self.report = v, path
        self._set_busy(False)
        decided = sum(bool(e.resolution) for e in v.exceptions)
        self.progress.configure(maximum=1, value=1)              # full bar = finished
        self.open_btn.configure(state="normal")
        s = gui_logic.summarise(v)
        st = s["status"]
        self.tiles["files"].configure(text=f"{s['reported']} / {s['expected']}")
        self.tiles["missing"].configure(text=s["missing"])
        self.tiles["ok"].configure(text=st["OK"])
        self.tiles["prov"].configure(text=st["Provisional"])
        self.tiles["block"].configure(text=st["Blocking"])
        self.tiles["escal"].configure(text=s["escalations"])
        self.tiles["waste"].configure(text="-" if s["wastage_pct"] is None else f"{s['wastage_pct']:.2f}%")
        self.tiles["splh"].configure(text="-" if s["median_splh"] is None else f"{s['median_splh']:.0f}")
        sev = s["severity"]
        note = (f"{s['files']} files read. {len(v.exceptions)} exceptions: {sev['Blocking']} blocking, {sev['Held for review']} held for review, "
                f"{sev['Warning']} warnings. Blocking files stay out of the consolidation until the outlet fixes them; "
                "held rows stay visible but aren't counted until HQ verifies them. Wastage and productivity "
                "figures exclude blocked files and held rows.")
        if not s["tier2"]:
            note += "  Stock take and incident checks were off (no recipes.xlsx / POS_items export)."
        if s["app_failures"]:
            note += f"  The app failed on {s['app_failures']} file(s) (error 26): see the Log tab."
        if decided:
            note += f"  {decided} HQ decision(s) from the consolidated workbook were applied."
        found = getattr(v, "findings", None) or []
        if found:
            note += f"  {len(found)} unusual pattern(s) worth a question: see the Unusual patterns tab."
        self.summary_note.configure(text=note)
        self.fill_status()
        names = v.cfg["error_names"]
        present = sorted({e.error for e in v.exceptions})
        self._box_error.configure(values=["All"] + [f"{n} - {names.get(n, '')}" for n in present])
        self._box_severity.configure(values=["All", "Blocking", "Held for review", "Warning"])
        self._box_outlet.configure(values=["All"] + sorted({e.outlet for e in v.exceptions}))
        if keep_filters:
            self.fill_exceptions()
        else:
            self.clear_filters()
        self.status.set(f"Week ending {v.week_end:%d %b %Y}: {s['files']} files, {len(v.exceptions)} exceptions, "
                        f"{st['Blocking']} blocking. Report: {path.name}")

    def fill_status(self):
        """Fill the Outlet status table from the validator's status table, the same rows as the exceptions report,
        with Outlet and Status first because those are what HQ scans for.
        """
        if not self.validator:
            return
        head, rows = self.validator.status_table()
        tree = self.status_tree
        cols = head[1:2] + head[2:3] + head[3:] + head[:1]           # Outlet, Status, KPIs..., File last
        tree.configure(columns=cols)
        for c in cols:
            tree.heading(c, text=c, command=lambda c=c: self._sort(tree, c, False))
            tree.column(c, width=230 if c == "File" else (90 if c in ("Outlet", "Status") else 175),
                        anchor="w" if c in ("File", "Outlet", "Status") else "e", stretch=c == "File")
        tree.delete(*tree.get_children())
        for s, colour in STATUS_COLOURS.items():
            tree.tag_configure(s, background=colour)
        want, text = self.status_filter.get(), self.status_text.get().strip().lower()
        for r in rows:
            ordered = [r[1], r[2]] + r[3:] + [r[0]]
            if text and text not in " ".join(map(str, ordered)).lower():
                continue
            if want in ("All", r[2]):
                tree.insert("", "end", values=["" if x is None else x for x in ordered], tags=(r[2],))

    def show_outlet_exceptions(self, _event=None):
        """Outlet status -> Exceptions tab, filtered to that outlet, with its first issue open in the viewer.

        Why: the question HQ asks is about an outlet, and this answers it in one click.
        """
        sel = self.status_tree.selection()
        if not sel:
            return
        outlet = self.status_tree.item(sel[0], "values")[0]
        self.clear_filters()
        self.ex_outlet.set(outlet)
        self.fill_exceptions()
        self.tabs.select(2)
        items = self.ex_tree.get_children()
        if items:
            self.ex_tree.selection_set(items[0])
            self.ex_tree.focus(items[0])
            self.ex_tree.focus_set()
        else:
            self.status.set(f"{outlet}: nothing to fix this week.")

    def select_issue(self, key):
        """Re-select a finding after the list is refilled (for example, after a decision), so HQ stays on the row
        they were working on.
        """
        for iid, e in self._ex_items.items():
            if (e.file, e.sheet, e.row, e.error) == key and self.ex_tree.exists(iid):
                self.ex_tree.selection_set(iid)
                self.ex_tree.focus(iid)
                self.ex_tree.see(iid)
                return
        self.show_issue()

    def clear_filters(self):
        """Reset every filter on the Exceptions tab and show all findings."""
        self.ex_sev.set("All"); self.ex_err.set("All"); self.ex_outlet.set("All"); self.ex_text.set("")
        self.fill_exceptions()

    def fill_exceptions(self):
        """Fill the Exceptions list with the findings that match the filters, each with its severity, rule,
        escalation and detail, and keep the selection where possible.
        """
        if not self.validator:
            return
        cfg = self.validator.cfg
        names = cfg["error_names"]
        escal = {int(k): v for k, v in (cfg.get("escalate_to") or {}).items()}
        tree = self.ex_tree
        tree.delete(*tree.get_children())
        self._ex_items = {}
        sev, err, outlet, text = self.ex_sev.get(), self.ex_err.get(), self.ex_outlet.get(), self.ex_text.get().lower()
        shown = 0
        for n, e in enumerate(sorted(self.validator.exceptions, key=lambda e: (e.outlet, e.error, e.row or 0))):
            if sev != "All" and e.severity != sev:
                continue
            if err != "All" and e.error != int(err.split(" - ")[0]):
                continue
            if outlet != "All" and e.outlet != outlet:
                continue
            decision = e.resolution or gui_logic.current_decision(self.validator, e)
            values = [e.outlet, e.sheet, e.row or "", e.error, names.get(e.error, ""), e.severity,
                      decision, e.detail + (f"  (escalate to {escal[e.error]})" if e.error in escal else "")]
            if text and text not in " ".join(map(str, values)).lower():
                continue
            iid = f"ex{n}"
            tree.insert("", "end", iid=iid, values=values, tags=(e.severity,))
            self._ex_items[iid] = e
            shown += 1
        self.ex_count.configure(text=f"{shown} of {len(self.validator.exceptions)} shown")
        self.show_issue()

    @staticmethod
    def _sort(tree, col, reverse):
        """Sort a table by a column: numbers numerically and text alphabetically, toggling the direction on each
        click.
        """
        def key(v):
            """Sort key that puts numbers before text and compares numbers as numbers, so '10' sorts after '9'."""
            try:
                return (0, float(v))
            except (TypeError, ValueError):
                return (1, str(v))
        items = [(key(tree.set(k, col)), k) for k in tree.get_children("")]
        items.sort(reverse=reverse)
        for i, (_, k) in enumerate(items):
            tree.move(k, "", i)
        tree.heading(col, command=lambda: App._sort(tree, col, not reverse))

    # ---------- outputs: open them, rebuilding first if anything changed ----------
    def _output_path(self, kind: str) -> Path:
        """Where each output for the current week lives (workbook, deck, notes folder), the same paths the full run
        writes to.
        """
        import deck
        out, week = Path(self.out_dir.get()), self.validator.week_end
        return {"workbook": outputs.consolidated_path(out, week), "deck": deck.deck_path(out, week),
                "notes": out / f"notes_{week:%Y%m%d}"}[kind]

    def build(self, kind: str):
        """Open an output, refreshing everything first if any input changed since the last run.
        'all' rebuilds everything from scratch (validate again included)."""
        if self.busy or not self.validator:
            return
        v, folder, out_dir = self.validator, Path(self.folder.get()), Path(self.out_dir.get())
        ok, why = gui_logic.outputs_current(v, folder, out_dir)
        if kind == "all" or not ok:
            self._set_busy(True, ("Rebuilding everything..." if kind == "all" else
                                  f"{why[0].upper() + why[1:]}: validating again and rebuilding the outputs..."))
            self._start_full_run(folder, v.week_end, out_dir, then=None if kind == "all" else kind)
            return
        self._open(self._output_path(kind))

    def _mark_fresh(self):
        """Show the green 'Outputs up to date' line with the run ID and time, so HQ can see the outputs match the
        current results.
        """
        v = self.validator
        if v is None:
            return
        self.fresh_var.set(f"\u2713 Outputs up to date (run {v.run_id}, {dt.datetime.now():%H:%M})")
        self.fresh_label.configure(foreground="#2E7D32")
        self._stale_shown = False

    def _watch_inputs(self):
        """Every few seconds: has anything the results depend on changed since the last run (a resent file,
        targets.xlsx, settings, decisions saved in the workbook)? Then say so. Any action that uses the outputs
        refreshes them first, so this is a heads-up, not a step HQ must remember."""
        try:
            if self.validator is not None and not self.busy:
                ok, why = gui_logic.outputs_current(self.validator, Path(self.folder.get()), Path(self.out_dir.get()))
                if not ok:
                    self.fresh_var.set(f"\u26a0 Out of date: {why}. Press Validate, or just carry on: "
                                       "emails and the Open buttons refresh everything first")
                    self.fresh_label.configure(foreground="#B3261E")
                    if not getattr(self, "_stale_shown", False):
                        logging.getLogger("kopi").info("Results out of date: %s", why)
                        self._stale_shown = True
        except Exception:
            pass
        self.after(3000, self._watch_inputs)

    # ---------- settings: edit thresholds and deadlines safely, then re-run ----------
    def load_thresholds(self):
        """Fill the thresholds form from the active settings. Thresholds this setup doesn't use (no stock take, so
        no food cost band) are greyed out rather than hidden, so the form looks the same for every chain.
        """
        path = self.rules_file()
        self.rules_var.set(f"Thresholds for {path}  (the previous version is kept as config.yaml.bak)")
        try:
            vals = gui_logic.read_thresholds(Path(self.folder.get()))
        except Exception:
            return
        for k, var in self.th_vars.items():                  # thresholds this setup doesn't use are greyed out
            var.set(str(vals[k]) if k in vals else "")
            self.th_entries[k].configure(state="normal" if k in vals else "disabled")

    def save_thresholds(self):
        """Check and save the thresholds (old file kept as .bak, change logged), then re-run the week, because a
        new threshold changes which findings are raised.
        """
        used = {k: v.get() for k, v in self.th_vars.items() if str(self.th_entries[k].cget("state")) != "disabled"}
        vals, problems = gui_logic.check_thresholds(used)
        if problems:
            messagebox.showerror("Thresholds not saved", "\n".join(problems))
            return
        try:
            gui_logic.save_thresholds(vals, self.rules_file())
        except Exception as e:
            messagebox.showerror("Thresholds not saved", f"{type(e).__name__}: {e}")
            return
        self._rerun_after_settings("Thresholds")

    def _rerun_after_settings(self, what: str):
        """New settings change the results, so validate again (and rebuild everything) straight away.

        Why straight away: the results on screen must always match the settings in force.
        """
        if self.validator is not None and not self.busy:
            self._set_busy(True, f"{what} saved to {self.rules_file().name}. Validating again with them and "
                                 "rebuilding the outputs...")
            self._start_full_run(Path(self.folder.get()), self.validator.week_end, Path(self.out_dir.get()))
        else:
            self.status.set(f"{what} saved to {self.rules_file().name}. They apply from the next Validate.")

    # ---------- sample data: generate a test week from the app ----------
    def open_generator(self):
        """Open the sample-data dialog, unless a run is in progress."""
        if not self.busy:
            GeneratorDialog(self)

    def generate(self, mode, out, weeks, fault_rate, seed, week_end, setup=None):
        """Generate sample data in the background, without an answer key (the key is for scoring, not for trying
        the app), then open the new folder ready to validate.
        """
        self._set_busy(True, f"Generating {mode} sample data in {out}...")

        def work():
            """Background step: run the generator, capture its one-line summary for the status bar, and open the
            generated folder.
            """
            try:
                import contextlib
                import io
                buf = io.StringIO()
                with contextlib.redirect_stdout(buf):
                    generate_data.run(mode, out, weeks, fault_rate, seed, week_end, answer_key=False, setup=setup)
                summary = buf.getvalue().strip().splitlines()[-1] if buf.getvalue().strip() else "Done"
                logging.getLogger("kopi").info("Sample data: %s", summary)
                self.q.put(("generated", out, f"Sample data ready: {summary}"))
            except Exception as e:
                logging.getLogger("kopi").error("Generator failed:\n%s", traceback.format_exc())
                self.q.put(("failed", f"{type(e).__name__}: {e}"))

        threading.Thread(target=work, daemon=True).start()

    # ---------- helpers: opening files, the Log tab, closing the app ----------
    def show_about(self):
        """Version, this build's SHA-256 and how to check a download. Reporting its own hash is traceability
        (which build made a report), not proof of authenticity: that check is done outside the app."""
        h = validate.build_hash()
        win = tk.Toplevel(self)
        win.title("About and verifying your copy")
        win.transient(self)
        win.resizable(False, False)
        f = ttk.Frame(win, padding=14)
        f.pack(fill="both")
        ttk.Label(f, text=APP_TITLE, style="Title.TLabel").pack(anchor="w")
        ttk.Label(f, text=f"Running from: {sys.executable if getattr(sys, 'frozen', False) else validate.HERE}",
                  foreground="#555").pack(anchor="w", pady=(4, 8))
        ttk.Label(f, text="This build's SHA-256 (recorded in every run's log and on the workbook's Run details sheet):"
                  ).pack(anchor="w")
        box = ttk.Entry(f, width=72)
        box.insert(0, h)
        box.configure(state="readonly")
        box.pack(anchor="w", fill="x", pady=(2, 8))
        ttk.Label(f, wraplength=560, justify="left", text=(
            "To check your download is genuine, don't rely on this window: a tampered copy could show any value. "
            "Instead, in PowerShell in the app's folder run\n\n"
            "    Get-FileHash .\\BranchReportConsolidator.exe\n\n"
            "and compare the result with the BranchReportConsolidator.exe line in SHA256SUMS.txt on the "
            "release page. GitHub also signs each release build (a build attestation): "
            "gh attestation verify <file> -R an6821-kopi-co/branch-report-consolidator proves it was built "
            "from the published source by the project's release workflow.")).pack(anchor="w")
        b = ttk.Frame(f)
        b.pack(fill="x", pady=(12, 0))

        def copy():
            """Copy the build's SHA-256 to the clipboard, so HQ can compare it with the release page without
            retyping it.
            """
            self.clipboard_clear()
            self.clipboard_append(h)
            self.status.set("Build SHA-256 copied.")
        ttk.Button(b, text="Copy SHA-256", command=copy).pack(side="left")
        ttk.Button(b, text="Close", command=win.destroy).pack(side="right")

    def open_report(self):
        """Open this week's exceptions report."""
        if self.report and self.report.exists():
            self._open(self.report)

    def _open(self, path: Path):
        """Open a file or folder with its usual program, with a clear message if it doesn't exist yet or can't be
        opened.
        """
        if not path.exists():
            messagebox.showwarning("Not found", f"{path} doesn't exist yet.")
            return
        try:
            open_path(path)
        except Exception as e:
            messagebox.showerror("Couldn't open", f"{path}\n{e}")

    def _append_log(self, text, level):
        """Add a line to the Log tab, coloured by level, scrolled to the end, and read-only to the user."""
        self.log_text.configure(state="normal")
        tag = "error" if level >= logging.ERROR else ("warning" if level >= logging.WARNING else "")
        self.log_text.insert("end", text + "\n", tag)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def on_close(self):
        """Close the window, asking first if a run is still going, so a half-built set of outputs isn't left behind
        by accident.
        """
        if self.busy and not messagebox.askyesno("Still running", "A run is still going. Quit anyway?"):
            return
        logging.getLogger("kopi").removeHandler(self.log_handler)
        self.destroy()


def _file_path(v, e) -> Path | None:
    """The path of the outlet file a finding is about, if it still exists."""
    f = next((f for f in v.files if f.path.name == e.file), None)
    return f.path if f and f.path.exists() else None


class GeneratorDialog(tk.Toplevel):
    """Make a full test data set: 40 outlets over several weeks, with realistic mistakes to find.
    (The 5-file timing-test kit and its answer key are facilitator tools: command line only.)"""

    def __init__(self, app: App):
        """The sample-data form: setup (café or mini-mart), output folder, number of weeks, fault rate, seed and
        week-ending date (defaulting to last Sunday). Defaults give a realistic test set with one click.
        """
        super().__init__(app)
        self.app = app
        self.title("Generate sample data")
        self.resizable(False, False)
        self.transient(app)
        last_sunday = dt.date.today() - dt.timedelta(days=(dt.date.today().weekday() + 1) % 7)
        self.weeks = tk.StringVar(value="8")
        self.rate = tk.StringVar(value="0.15")
        self.seed = tk.StringVar(value="6821")
        self.week = tk.StringVar(value=f"{last_sunday:%Y-%m-%d}")
        self.out = tk.StringVar(value=str(Path(app.folder.get()).parent / "sample_data"))
        self.choices = {"Kopi & Co (café chain, 40 outlets)": None}
        self.choices.update({f"{company} ({name})": name for name, company in generate_data.setups().items()})
        self.setup = tk.StringVar(value=next(iter(self.choices)))
        f = ttk.Frame(self, padding=14)
        f.pack(fill="both")
        ttk.Label(f, text="Makes a week-by-week set of branch files, with realistic mistakes for the app to find.",
                  wraplength=420).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))
        ttk.Label(f, text="Setup").grid(row=1, column=0, sticky="w", pady=2)
        ttk.Combobox(f, textvariable=self.setup, values=list(self.choices), state="readonly", width=40
                     ).grid(row=1, column=1, columnspan=2, sticky="w", padx=6)
        rows = [("Weeks", self.weeks), ("Share of files with faults (0-0.5)", self.rate), ("Seed", self.seed),
                ("Last week ending (Sunday)", self.week)]
        for i, (label, var) in enumerate(rows, 2):
            ttk.Label(f, text=label).grid(row=i, column=0, sticky="w", pady=2)
            ttk.Entry(f, textvariable=var, width=14).grid(row=i, column=1, sticky="w", padx=6)
        ttk.Label(f, text="Save to").grid(row=6, column=0, sticky="w", pady=2)
        ttk.Entry(f, textvariable=self.out, width=46).grid(row=6, column=1, sticky="we", padx=6)
        ttk.Button(f, text="Browse...", command=self._browse).grid(row=6, column=2)
        ttk.Label(f, text="The folder gets the branch files plus the lists and till exports the app needs "
                          "(and, for a ready-made setup, its own config.yaml).", foreground="#666", wraplength=420).grid(row=7, column=0, columnspan=3,
                                                                                       sticky="w", pady=(6, 10))
        b = ttk.Frame(f)
        b.grid(row=8, column=0, columnspan=3, sticky="e")
        ttk.Button(b, text="Cancel", command=self.destroy).pack(side="right")
        ttk.Button(b, text="Generate", style="Accent.TButton", command=self._go).pack(side="right", padx=6)
        self.grab_set()

    def _browse(self):
        """Choose where to save the generated data."""
        d = filedialog.askdirectory(parent=self, title="Save sample data to")
        if d:
            self.out.set(d)

    def _go(self):
        """Check the form (1 to 12 weeks, a fault share from 0 to 0.5, a whole-number seed, a Sunday) and start
        generating. Mistakes are listed together, so the user fixes them in one go. Writing into a folder that
        already has files needs a yes first, because files with the same names would be overwritten.
        """
        problems = []
        try:
            weeks = int(self.weeks.get())
            if not 1 <= weeks <= 12:
                problems.append("Weeks must be 1-12")
        except ValueError:
            problems.append("Weeks must be a whole number")
        try:
            rate = float(self.rate.get())
            if not 0 <= rate <= 0.5:
                problems.append("Share of files with faults must be 0-0.5")
        except ValueError:
            problems.append("Share of files with faults must be a number, e.g. 0.15")
        try:
            seed = int(self.seed.get())
        except ValueError:
            problems.append("Seed must be a whole number")
        try:
            week = gui_logic.parse_week(self.week.get())
        except ValueError as e:
            problems.append(str(e))
        out = Path(self.out.get())
        if out.exists() and any(out.iterdir()) and not messagebox.askyesno(
                "Folder not empty", f"{out} already has files. Files with the same names will be overwritten. "
                "Continue?", parent=self):
            return
        if problems:
            messagebox.showerror("Check the settings", "\n".join(problems), parent=self)
            return
        self.destroy()
        self.app.generate("full", out, weeks, rate, seed, week, setup=self.choices[self.setup.get()])


def selftest() -> int:
    """No window: validate each bundled example and build every output into a scratch folder.
    Writes selftest.txt next to the app and returns 0 if all of it worked (the release build checks this)."""
    import tempfile
    lines, ok = [], True
    for label, sub in EXAMPLES:
        folder = validate.HERE / "examples" / sub
        try:
            week = gui_logic.available_weeks(folder)[0]
            out = Path(tempfile.mkdtemp(prefix="selftest_"))
            v, _, fu = gui_logic.full_run(folder, week, out)          # validate + every output, as Validate does
            built = [k for k in gui_logic.OUTPUT_KINDS if gui_logic.outputs_current(v, folder, out)[0]]
            if len(built) != len(gui_logic.OUTPUT_KINDS):
                raise RuntimeError("outputs not up to date after a full run")
            template.build_template(folder, out / "template.xlsx")
            import mailer
            _, drafts, _ = mailer.make_drafts(v, out, mode="eml")
            lines.append(f"OK   {sub}: {len(v.files)} files, {len(v.exceptions)} exceptions, "
                         f"{len(getattr(v, 'findings', []))} unusual patterns, "
                         f"{len(built)} outputs + template, {len(fu.open_items)} follow-ups, {len(drafts)} email drafts")
        except Exception:
            ok = False
            lines.append(f"FAIL {sub}:\n{traceback.format_exc()}")
    (validate.HERE / "selftest.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("\n".join(lines))
    return 0 if ok else 1


def main():
    """Start the app, on a folder if one is given on the command line. '--selftest' validates both examples and
    builds every output without a window. CI runs it on the packaged .exe, so a broken build can't be released.
    """
    if "--selftest" in sys.argv:
        raise SystemExit(selftest())
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    App(folder).mainloop()


if __name__ == "__main__":
    main()
