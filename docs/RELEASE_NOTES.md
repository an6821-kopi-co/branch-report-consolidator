## Branch Report Consolidator v1.1.0

Checks every branch's weekly Excel report against your business rules, consolidates what can be trusted, chases what's late or wrong, writes each branch a note saying exactly what to fix and how it is doing against its targets, and builds the meeting deck.

### What's new in v1.1.0

- **Feedback for every branch:** each note now shows the branch's week against the chain median, its quarter and its targets (table and chart), and its last 8 weeks as a chart with the trend in plain words.
- **Targets set by HQ, branch by branch:** **Targets sheet...** suggests each branch's own 8-week average in grey; HQ types the targets it wants. Only HQ's entries are used, and every change is logged.
- **Every branch gets an email:** clean branches are emailed automatically through Outlook after HQ confirms; anything with an error is a draft for HQ to check. Never twice, never to placeholder addresses, all logged in `email_log.csv`.
- Examples now cover 8 weeks. No change to any rule or threshold.

### Download and run (Windows, no Python needed)

1. Under **Assets** below, click **BranchReportConsolidator-v1.1.0-windows.zip** (about 34 MB). Not "Source code": that is the raw code and needs Python.
2. Right-click the downloaded zip › **Extract All…** › **Extract**. Documents or Desktop is fine; avoid Program Files.
3. Open the extracted **BranchReportConsolidator** folder and double-click **BranchReportConsolidator.exe**. If Windows hides file endings, it shows as **BranchReportConsolidator** with type **Application**. The README.txt beside it repeats these steps.
4. If Windows says "Windows protected your PC", click **More info › Run anyway**. The app isn't code-signed; Windows asks only the first time.
5. It opens on an example week. Press **Validate**, look through the tabs, then press **Build all three**. Keep the files in the folder together: the app reads its rules (config.yaml) and the examples from there.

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
