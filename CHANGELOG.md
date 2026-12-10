# Changelog

What changed in each version of the Branch Report Consolidator. Newest first.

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
