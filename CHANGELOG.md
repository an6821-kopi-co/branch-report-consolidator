# Changelog

What changed in each version of the Branch Report Consolidator. Newest first.

## Documentation - 30 December 2026

Comments and docstrings only; no change to how the app behaves (the code is identical once docstrings are set aside, checked by comparing each module's syntax tree).

- Every function and class, tests included, now has a docstring saying what it does and why: the rule it serves, the edge case it guards against, or the design choice behind it.
- Section comments in the larger modules now say what each part is for, not just its name.
- `docs/DEVELOPER.md` describes the convention.

## v1.2.2 - 28 December 2026

No procedural gaps between a change and the outputs. No change to any rule or threshold.

- **One step builds everything.** Validate builds the exceptions report, consolidated workbook, every outlet note, the flash deck and the follow-up tracker from the same run, and stamps them (`outputs_<date>.json`: run ID plus the size and modified time of every input). The output buttons are now **Open workbook**, **Open outlet notes**, **Open flash deck** and **Rebuild all**.
- **Decisions update everything.** Accept / Reject in the app now rebuilds the notes, deck and tracker as well as the workbook. Decisions saved in Excel, a resent outlet file, an edited `targets.xlsx` or new settings mark the outputs out of date within 3 seconds, with what changed; saving settings in the app re-runs straight away.
- **Never opened or emailed stale.** Any Open button and Email branches validate and rebuild first when anything changed; notes carry a `.built_from` stamp and the emails rebuild any note older than the latest run.
- **Old drafts replaced.** Making the emails again moves the earlier `.eml` for that outlet to `superseded/` (with the time), or moves the app's own earlier Outlook draft (tagged with the outlet and week) to Deleted Items. Nothing HQ wrote and nothing already sent is touched. After a decision on an outlet that already had an email this week, the app offers to make it again.
- **All or nothing.** The app refuses, changing nothing, while any output is open in Excel, Word or PowerPoint, so the files never disagree with each other.
- Faster re-runs: HQ's own files (POS exports, masters, recipes) are read once and reused until they change.

## v1.2.1 - 25 December 2026

- Top bar: **About / verify** moved under **Generate sample data**; Make blank template, Generate sample data and About / verify are now one column of equal-width buttons. No change to any rule, output or check.

## v1.2.0 - 25 December 2026

Download security and an easier way to review mistakes, from the W05 demo feedback. No change to any rule or threshold.

- **Verify your download.** Every release now publishes `SHA256SUMS.txt` (SHA-256 of the zip and of the `.exe`) and lists the same fingerprints in its notes; README.txt inside the zip repeats the check. Each build also carries a **build attestation** signed by GitHub, recording that this repository's release workflow built it from the tagged commit (`gh attestation verify`). The README explains what a hash proves and what it doesn't.
- **Which build made a report.** The app records its own SHA-256 at the start of every run's log and on the workbook's **Run details** sheet; **About / verify** shows it with the steps to check a copy. This is for traceability, not a security check.
- **See each mistake inside the app.** A new issue viewer under the Exceptions list shows the outlet's own sheet around the problem row, with the bad cell marked, the rule, what was found and what to do. Previous / Next (or arrow keys) step through issues; **Open in Excel at this cell** jumps to it. Read-only: the outlet's file is never changed.
- **Accept or Reject held rows from the app.** HQ confirms each decision; the app stores it in the consolidated workbook (the same column as deciding in Excel), validates again and rebuilds the workbook. Each one is logged with who, when and the row's fingerprint in `hq_decisions_log.csv`. It refuses, recording nothing, while the workbook is open in Excel. **Clear decision** undoes it.
- **Outlet status:** Find box, a colour legend, clearer status colours, and double-click or Enter opens the outlet's first issue in the viewer.
- **Branch notes:** the 8-week trend chart dates every week, and the at-a-glance chart says "Chain median" rather than "Chain".

## v1.1.0 - 9 December 2026

Performance feedback for every branch, targets set by HQ, and automatic emails to clean branches. No change to any rule or threshold.

- **Branch notes** now show, after what to fix: the branch's week against the chain median, its quarter among the branches (no league table) and its targets, in a table and a chart; and its last 8 weeks as a chart, with the trend in plain words and how often it met its target. Weeks whose file was missing or blocked are gaps, never zeros, and no trend is claimed with fewer than 4 usable weeks.
- **Targets, branch by branch, set by HQ.** **Targets sheet...** writes `targets.xlsx` with the app's suggestion in grey (each branch's own 8-week average) next to an empty HQ target column. Only HQ's entries are used; invalid ones are ignored and listed. The file is fingerprinted every run and every target change is logged.
- **Every branch gets an email.** Clean branches get an acknowledgement with this week's headline figures, sent automatically through HQ's Outlook after HQ confirms the batch. Branches with anything to fix still get a draft for HQ to check and send. Guardrails: Outlook only, never to placeholder addresses, never twice in a week. Every email is recorded in `email_log.csv` with the run ID and user. Both behaviours can be switched off in Settings.
- **Faster history.** Earlier weeks' branch figures are cached in `_history/` and reused only while every input file and the rules are unchanged (SHA-256), so 8 weeks of history doesn't mean re-checking 300 files. The deck's trend slide uses the same cache (about 30 seconds down to under one), and the notes redraw one chart per shape instead of building 80 from scratch.
- **Examples** now cover 8 weeks (4 Oct to 22 Nov 2026), with branches that improve, hold steady or slip, and an illustrative `targets.xlsx`.
- New dependency: matplotlib (charts in the notes).

## v1.0.1 - 8 December 2026

Audit trail and clearer guidance. No change to any rule or threshold.

- Every run is identified in the log and the workbook: run ID, app version, settings file and its fingerprint, who ran it, and how long it took.
- Every input file is fingerprinted (SHA-256) and listed on a new **Run details** sheet.
- The log has one line per outlet with its status and the rules it broke.
- Every HQ decision is logged with its outcome and listed on a new **Decisions log** sheet.
- Saving settings logs each value changed (old → new) and who changed it.
- Error 26 now tells HQ what to do next, with the run ID to quote.
- The window title shows the app version.
- Mac: step-by-step start instructions; `run_mac_linux.sh` is marked runnable.
- Clearer download steps in the README, user guide and release notes: pick the Windows zip under Assets, not "Source code".

## v1.0.0 - 1 December 2026

First public release.

- Checks each outlet's weekly Excel report against up to 26 business rules and points to the exact cell.
- Unusual patterns: flags wastage, labour productivity and forecast accuracy that stand out from other outlets or the outlet's own recent weeks (median and MAD; never changes a status on its own).
- Follow-up tracker with a configurable submission deadline; lists late, missing and rejected submissions across weeks.
- Email drafts to chase each outlet, saved as Outlook drafts or .eml files. Nothing is sent automatically.
- Outputs: consolidated Excel workbook, a Word note per outlet, a PowerPoint flash deck.
- Two ready-made setups: Kopi & Co (40-outlet café chain) and GreenBasket (24-store mini-mart chain).
- Make blank template button.
- Windows app (no Python needed), automated tests on Windows and Linux, and a self-test of every build.
