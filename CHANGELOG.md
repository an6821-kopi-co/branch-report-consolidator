# Changelog

What changed in each version of the Branch Report Consolidator. Newest first.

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
