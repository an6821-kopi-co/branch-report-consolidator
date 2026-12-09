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
import template
import validate

APP_TITLE = f"Branch Report Consolidator v{validate.APP_VERSION}"
EXAMPLES = [("Kopi & Co: café chain, 40 outlets (stock take and incidents)", "sample_input"),
            ("GreenBasket: mini-mart chain, 24 stores (wastage and hours)", "minimart_input")]
STATUS_COLOURS = {"OK": "#e5f4e4", "Provisional": "#f9eeda", "Blocking": "#fbebeb"}
SEVERITY_COLOURS = {"Blocking": "#fbebeb", "Held for review": "#f9eeda", "Warning": "#fffbe6"}


class QueueLogHandler(logging.Handler):
    """Sends log records to the window through the queue (never touches widgets from a thread)."""

    def __init__(self, q: queue.Queue):
        super().__init__()
        self.q = q
        self.setFormatter(logging.Formatter("%(asctime)s  %(levelname)-7s %(message)s", "%H:%M:%S"))

    def emit(self, record):
        self.q.put(("log", self.format(record), record.levelno))


def open_path(path: Path) -> None:
    """Open a file or folder with the computer's default program (Excel for .xlsx)."""
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa: S606 - opening the user's own report
    else:
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(path)])


class App(tk.Tk):
    def __init__(self, folder: Path | None = None):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1180x760")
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

    # ---------- layout ----------
    def _style(self):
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
        ttk.Button(top, text="Make blank template...", command=self.make_template).grid(row=0, column=5, sticky="e")

        ttk.Label(top, text="Input folder").grid(row=1, column=0, sticky="w", pady=(8, 2))
        ttk.Entry(top, textvariable=self.folder, width=70).grid(row=1, column=1, columnspan=3, sticky="we", pady=(8, 2))
        ttk.Button(top, text="Browse...", command=self.choose_folder).grid(row=1, column=4, padx=4, pady=(8, 2))
        ttk.Button(top, text="Generate sample data...", command=self.open_generator).grid(row=1, column=5, pady=(8, 2))

        ttk.Label(top, text="Week ending (Sunday)").grid(row=2, column=0, sticky="w", pady=2)
        self.week_box = ttk.Combobox(top, textvariable=self.week, width=14)
        self.week_box.grid(row=2, column=1, sticky="w", pady=2)
        ttk.Label(top, text="Reports to").grid(row=2, column=2, sticky="e", padx=(12, 4))
        ttk.Entry(top, textvariable=self.out_dir, width=40).grid(row=2, column=3, sticky="we", pady=2)
        ttk.Button(top, text="Browse...", command=self.choose_out_dir).grid(row=2, column=4, padx=4, pady=2)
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
        for kind, text in (("workbook", "Consolidated workbook"), ("notes", "Outlet notes (Word)"),
                           ("deck", "Flash deck (PowerPoint)"), ("all", "Build all three")):
            b = ttk.Button(actions, text=text, state="disabled", command=lambda k=kind: self.build(k))
            b.pack(side="left", padx=2)
            self.out_btns[kind] = b

        prog = ttk.Frame(self, padding=(12, 0))
        prog.pack(fill="x")
        self.progress = ttk.Progressbar(prog, mode="determinate")
        self.progress.pack(fill="x")

        self.tabs = ttk.Notebook(self, padding=(12, 6))
        self.tabs.pack(fill="both", expand=True)
        self._build_summary()
        self._build_status()
        self._build_exceptions()
        self._build_followup()
        self._build_patterns()
        self._build_settings()
        self._build_log()

        ttk.Label(self, textvariable=self.status, relief="sunken", anchor="w", padding=(8, 3)).pack(fill="x")

    def _build_summary(self):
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
        ttk.Label(bar, text="Double-click an outlet to see its exceptions.", foreground="#666").pack(side="left", padx=12)
        self.status_tree = self._tree(f, ["Outlet"], [80])
        self.status_tree.bind("<Double-1>", self.show_outlet_exceptions)

    def _build_exceptions(self):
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
        cols = ["Outlet", "Sheet", "Row", "#", "Error", "Severity", "Escalate to", "Detail"]
        self.ex_tree = self._tree(f, cols, [60, 100, 45, 35, 290, 110, 110, 460])
        for sev, colour in SEVERITY_COLOURS.items():
            self.ex_tree.tag_configure(sev, background=colour)

    def _build_followup(self):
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
        if self.busy or not self.validator:
            return
        v, out_dir = self.validator, Path(self.out_dir.get())
        self._set_busy(True, "Preparing emails...")

        def prepare():
            try:
                drafts, sendable = gui_logic.email_plan(v, out_dir)
                self.q.put(("confirm_email", drafts, sendable))
            except Exception as e:
                logging.getLogger("kopi").error("Email drafts failed:\n%s", traceback.format_exc())
                self.q.put(("failed", f"{type(e).__name__}: {e}"))

        threading.Thread(target=prepare, daemon=True).start()

    def _deliver_emails(self, send: bool):
        """Second step, after HQ has seen what would be sent: send the clean ones (if agreed), draft the rest."""
        v, out_dir = self.validator, Path(self.out_dir.get())
        self._set_busy(True, "Sending and drafting emails..." if send else "Making email drafts...")

        def work():
            try:
                mode, drafts, folder = gui_logic.email_drafts(v, out_dir, send=send)
                fu = gui_logic.follow_up(v, Path(self.folder.get()), out_dir)   # resend dates now run from the emails
                self.q.put(("drafted", mode, drafts, folder, fu))
            except Exception as e:
                logging.getLogger("kopi").error("Email drafts failed:\n%s", traceback.format_exc())
                self.q.put(("failed", f"{type(e).__name__}: {e}"))

        threading.Thread(target=work, daemon=True).start()

    def _build_patterns(self):
        f = ttk.Frame(self.tabs, padding=8)
        self.tabs.add(f, text="Unusual patterns")
        self.pat_label = ttk.Label(f, text="Validate a week to see figures that stand out.", foreground="#444",
                                   wraplength=1100, justify="left")
        self.pat_label.pack(fill="x", pady=(0, 6))
        cols = ["Outlet", "Figure", "This week vs usual", "Compared with", "z", "Question to ask"]
        self.pat_tree = self._tree(f, cols, [70, 230, 300, 170, 50, 520])

    def fill_patterns(self, v):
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
        self.sub_title.set(f"Deadline and emails for {self.rules_file()}")
        try:
            vals = gui_logic.read_submission(Path(self.folder.get()))
        except Exception:
            return
        for k, var in self.sub_vars.items():
            var.set(bool(vals.get(k)) if isinstance(var, tk.BooleanVar) else str(vals.get(k, "")))

    def save_submission(self):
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
        self.status.set("Deadline and email settings saved. They apply from the next Validate.")
        messagebox.showinfo("Settings saved", f"Saved to {self.rules_file()}. Validate again to apply them.")

    def _build_log(self):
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

    # ---------- inputs ----------
    def choose_folder(self):
        d = filedialog.askdirectory(title="Folder with this week's outlet files", initialdir=self.folder.get())
        if d:
            self.folder.set(d)
            self.out_dir.set(str(Path(d) / "reports"))
            self.refresh_inputs(pick_week=True)

    def choose_out_dir(self):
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
        return validate.config_path(Path(self.folder.get()))

    def open_example(self, sub: str):
        folder = validate.HERE / "examples" / sub
        if not folder.is_dir():
            messagebox.showwarning("Example not found", f"{folder} isn't there. Download the full release again.")
            return
        self.folder.set(str(folder))
        self.out_dir.set(str(folder / "reports"))
        self.refresh_inputs(pick_week=True)
        self.status.set(f"Example loaded: {folder.name}. Press Validate.")

    def make_template(self):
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
        """targets.xlsx in the data folder: the app's suggestions in grey, HQ's own targets kept."""
        if self.busy or not self.validator:
            return
        v = self.validator
        self._set_busy(True, "Working out suggested targets from the last 8 weeks...")

        def work():
            try:
                import insights
                path = insights.make_targets_sheet(v)
                self.q.put(("built", f"Targets sheet ready: {path}. Grey = suggestion; type HQ's targets "
                                     "next to them, save, then validate again.", [path]))
            except Exception as e:
                logging.getLogger("kopi").error("Targets sheet failed:\n%s", traceback.format_exc())
                self.q.put(("failed", f"{type(e).__name__}: {e}"))

        threading.Thread(target=work, daemon=True).start()

    # ---------- validation ----------
    def run_validation(self):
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
        self._set_busy(True, f"Validating week ending {week:%d %b %Y}...")

        def work():
            try:
                v, path = gui_logic.run_validation(
                    folder, week, out_dir, lambda d, n, msg: self.q.put(("progress", d, n, msg)))
                try:
                    fu = gui_logic.follow_up(v, folder, out_dir)
                except Exception:                     # the tracker must never stop the week's results
                    logging.getLogger("kopi").error("Follow-up tracker failed:\n%s", traceback.format_exc())
                    fu = None
                self.q.put(("validated", v, path, fu))
            except Exception as e:  # shown to the user, logged in full
                logging.getLogger("kopi").error("Validation failed:\n%s", traceback.format_exc())
                self.q.put(("failed", f"{type(e).__name__}: {e}"))

        threading.Thread(target=work, daemon=True).start()

    def _set_busy(self, busy: bool, msg: str = ""):
        self.busy = busy
        self.run_btn.configure(state="disabled" if busy else "normal")
        for b in getattr(self, "out_btns", {}).values():
            b.configure(state="disabled" if busy or not self.validator else "normal")
        self.configure(cursor="watch" if busy else "")
        if msg:
            self.status.set(msg)
        if busy:
            self.progress.configure(value=0, maximum=1)

    def _poll(self):
        """Read the worker's messages. Only this method changes widgets after a run starts."""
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
                    self._show_results(msg[1], msg[2])
                    self.fill_followup(msg[3])
                    self.fill_patterns(msg[1])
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

    def _show_results(self, v, path):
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
        self.clear_filters()
        self.status.set(f"Week ending {v.week_end:%d %b %Y}: {s['files']} files, {len(v.exceptions)} exceptions, "
                        f"{st['Blocking']} blocking. Report: {path.name}")

    def fill_status(self):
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
        want = self.status_filter.get()
        for r in rows:
            ordered = [r[1], r[2]] + r[3:] + [r[0]]
            if want in ("All", r[2]):
                tree.insert("", "end", values=["" if x is None else x for x in ordered], tags=(r[2],))

    def show_outlet_exceptions(self, _event=None):
        sel = self.status_tree.selection()
        if not sel:
            return
        outlet = self.status_tree.item(sel[0], "values")[0]
        self.clear_filters()
        self.ex_outlet.set(outlet)
        self.fill_exceptions()
        self.tabs.select(2)

    def clear_filters(self):
        self.ex_sev.set("All"); self.ex_err.set("All"); self.ex_outlet.set("All"); self.ex_text.set("")
        self.fill_exceptions()

    def fill_exceptions(self):
        if not self.validator:
            return
        cfg = self.validator.cfg
        names = cfg["error_names"]
        escal = {int(k): v for k, v in (cfg.get("escalate_to") or {}).items()}
        tree = self.ex_tree
        tree.delete(*tree.get_children())
        sev, err, outlet, text = self.ex_sev.get(), self.ex_err.get(), self.ex_outlet.get(), self.ex_text.get().lower()
        shown = 0
        for e in sorted(self.validator.exceptions, key=lambda e: (e.outlet, e.error, e.row or 0)):
            if sev != "All" and e.severity != sev:
                continue
            if err != "All" and e.error != int(err.split(" - ")[0]):
                continue
            if outlet != "All" and e.outlet != outlet:
                continue
            values = [e.outlet, e.sheet, e.row or "", e.error, names.get(e.error, ""), e.severity,
                      escal.get(e.error, ""), e.detail]
            if text and text not in " ".join(map(str, values)).lower():
                continue
            tree.insert("", "end", values=values, tags=(e.severity,))
            shown += 1
        self.ex_count.configure(text=f"{shown} of {len(self.validator.exceptions)} shown")

    @staticmethod
    def _sort(tree, col, reverse):
        def key(v):
            try:
                return (0, float(v))
            except (TypeError, ValueError):
                return (1, str(v))
        items = [(key(tree.set(k, col)), k) for k in tree.get_children("")]
        items.sort(reverse=reverse)
        for i, (_, k) in enumerate(items):
            tree.move(k, "", i)
        tree.heading(col, command=lambda: App._sort(tree, col, not reverse))

    # ---------- outputs ----------
    def build(self, kind: str):
        if self.busy or not self.validator:
            return
        v, folder, out_dir = self.validator, Path(self.folder.get()), Path(self.out_dir.get())
        kinds = ["workbook", "notes", "deck"] if kind == "all" else [kind]
        self._set_busy(True, f"Building {', '.join(kinds)}...")

        def work():
            try:
                opened = []
                for i, k in enumerate(kinds):
                    self.q.put(("progress", i, len(kinds), f"Building {k}..."))
                    opened.append(gui_logic.build_output(k, v, folder, out_dir))
                self.q.put(("progress", len(kinds), len(kinds), "Done"))
                msg = "Built: " + ", ".join(p.name for p in opened)
                if "workbook" in kinds:
                    msg += ".  To decide on held rows: fill the HQ decision column, save, then Validate again."
                self.q.put(("built", msg, opened if kind != "all" else [out_dir]))
            except Exception as e:
                logging.getLogger("kopi").error("Building %s failed:\n%s", kind, traceback.format_exc())
                self.q.put(("failed", f"{type(e).__name__}: {e}"))

        threading.Thread(target=work, daemon=True).start()

    # ---------- settings ----------
    def load_thresholds(self):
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
        self.status.set("Thresholds saved. They apply from the next run.")
        messagebox.showinfo("Thresholds saved", f"Saved to {self.rules_file()}. Run Validate again to apply them.")

    # ---------- sample data ----------
    def open_generator(self):
        if not self.busy:
            GeneratorDialog(self)

    def generate(self, mode, out, weeks, fault_rate, seed, week_end, setup=None):
        self._set_busy(True, f"Generating {mode} sample data in {out}...")

        def work():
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

    # ---------- helpers ----------
    def open_report(self):
        if self.report and self.report.exists():
            self._open(self.report)

    def _open(self, path: Path):
        if not path.exists():
            messagebox.showwarning("Not found", f"{path} doesn't exist yet.")
            return
        try:
            open_path(path)
        except Exception as e:
            messagebox.showerror("Couldn't open", f"{path}\n{e}")

    def _append_log(self, text, level):
        self.log_text.configure(state="normal")
        tag = "error" if level >= logging.ERROR else ("warning" if level >= logging.WARNING else "")
        self.log_text.insert("end", text + "\n", tag)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def on_close(self):
        if self.busy and not messagebox.askyesno("Still running", "A run is still going. Quit anyway?"):
            return
        logging.getLogger("kopi").removeHandler(self.log_handler)
        self.destroy()


class GeneratorDialog(tk.Toplevel):
    """Make a full test data set: 40 outlets over several weeks, with realistic mistakes to find.
    (The 5-file timing-test kit and its answer key are facilitator tools: command line only.)"""

    def __init__(self, app: App):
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
        d = filedialog.askdirectory(parent=self, title="Save sample data to")
        if d:
            self.out.set(d)

    def _go(self):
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
            v, _ = gui_logic.run_validation(folder, week, out)
            built = [gui_logic.build_output(k, v, folder, out) for k in ("workbook", "notes", "deck")]
            template.build_template(folder, out / "template.xlsx")
            fu = gui_logic.follow_up(v, folder, out)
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
    if "--selftest" in sys.argv:
        raise SystemExit(selftest())
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    App(folder).mainloop()


if __name__ == "__main__":
    main()
