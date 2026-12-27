## Branch Report Consolidator v1.2.2

Checks every branch's weekly Excel report against your business rules, consolidates what can be trusted, chases what's late or wrong, writes each branch a note saying exactly what to fix and how it is doing against its targets, and builds the meeting deck.

### What's new in v1.2.2

- **Everything downstream updates itself.** Validate now builds every output in one step: the exceptions report, the consolidated workbook, every outlet's note, the flash deck and the follow-up tracker. An Accept or Reject in the app rebuilds all of them, not just the workbook.
- **Nothing can go out stale.** The app watches what the results depend on (outlet files, decisions saved in the workbook, `targets.xlsx`, settings) and says within seconds when the outputs are out of date, and what changed. Opening an output or emailing branches refreshes everything first; it never opens or attaches an out-of-date file.
- **No old drafts left behind.** Making the emails again replaces the app's earlier unsent draft for that outlet (kept on record), so after a decision only the updated note can be sent. After a decision on an outlet that already had an email this week, the app offers to make it again.
- **All or nothing.** If any output is open in Excel, Word or PowerPoint, the app refuses and changes nothing until it is closed.
- The buttons are now **Open workbook**, **Open outlet notes**, **Open flash deck** and **Rebuild all**. No change to any rule or threshold.

### New in v1.2.1

- Tidier top bar: **About / verify** sits under **Generate sample data**.

### New in v1.2.0

- **Verify your download:** the SHA-256 fingerprints of the zip and the `.exe` are listed at the end of these notes and in **SHA256SUMS.txt** under Assets, and each build carries a build attestation signed by GitHub. See step 2 below.
- **See each mistake inside the app:** select an issue and the outlet's own sheet appears below the list, with the bad cell marked and what to do. Double-click an outlet on **Outlet status** to start.
- **Accept or Reject held rows from the app:** confirmed by HQ, saved to the consolidated workbook, re-validated straight away, and logged with who, when and the row's fingerprint.
- Clearer status colours, a Find box, and every week dated on the notes' trend chart. No change to any rule or threshold.

### Download and run (Windows, no Python needed)

1. Under **Assets** below, click **BranchReportConsolidator-v1.2.2-windows.zip** (about 69 MB). Not "Source code": that is the raw code and needs Python.
2. **Check it is genuine (one minute):** in PowerShell in your Downloads folder, run `Get-FileHash .\BranchReportConsolidator-v1.2.2-windows.zip`. The hash must match the zip's line in the table at the end of these notes. If it doesn't, delete it and download again.
3. Right-click the downloaded zip › **Extract All…** › **Extract**. Documents or Desktop is fine; avoid Program Files.
4. Open the extracted **BranchReportConsolidator** folder and double-click **BranchReportConsolidator.exe**. If Windows hides file endings, it shows as **BranchReportConsolidator** with type **Application**. The README.txt beside it repeats these steps.
5. If Windows says "Windows protected your PC", click **More info › Run anyway**. The app isn't code-signed; Windows asks only the first time.
6. It opens on an example week. Press **Validate**, look through the tabs, then **Open workbook**, **Open outlet notes** or **Open flash deck** (Validate has built them all). Keep the files in the folder together: the app reads its rules (config.yaml) and the examples from there.

**Mac** (the .exe is Windows-only, so the app runs from the code):

1. Install Python 3.11+ from [python.org](https://www.python.org/downloads/). The Mac's built-in Python is usually too old.
2. Download **Source code (zip)** below and double-click it to unzip.
3. Open **Terminal**, type `cd ` (with a space), drag the unzipped folder into the window and press Return.
4. Type `bash run_mac_linux.sh` and press Return. The first start installs what it needs in about a minute.

**Linux, or Windows from the code:** same steps, then `bash run_mac_linux.sh` (Linux) or double-click `run_windows.bat` (Windows).

### What's in it

- **Up to 26 rules:** wrong week, old template, unknown item codes, impossible hours, stock that doesn't add up, unreported food-safety incidents, and a safety net that sets aside anything the app can't read.
- **Unusual patterns:** flags branches whose wastage, labour productivity or forecast accuracy stands out from their peers or their own recent weeks, even when no rule is broken. Statistical (median and MAD); it never changes an outlet's status on its own.
- **Follow-up tracker:** a deadline you set (day and time), a running list of late, missing and rejected submissions across weeks, and repeat offenders.
- **Emails:** one per branch with its note attached. Clean branches are sent automatically after HQ confirms (Outlook); branches with anything to fix get a draft for HQ to check and send.
- **Outputs:** a consolidated Excel workbook with HQ accept/reject decisions, a Word note per branch, a PowerPoint flash deck.
- **Two ready-made setups** with example data: Kopi & Co (40-outlet café chain) and GreenBasket (24-store mini-mart chain). Same code, different settings file.
- **Make blank template:** the workbook branches fill in, with dropdowns and checks built from the same rules.
- Every release passes the automated tests and a self-test of the packaged app before it's attached here.

Built for AN6821 Office Process Automation with Python, MSc Business Analytics, NTU. All companies and data are fictional. © 2026 the AN6821 Kopi & Co project team. All rights reserved; see LICENSE.
