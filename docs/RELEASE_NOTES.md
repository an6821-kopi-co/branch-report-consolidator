## Branch Report Consolidator v1.0.1

Checks every branch's weekly Excel report against your business rules, consolidates what can be trusted, chases what's late or wrong, writes each branch a note saying exactly what to fix, and builds the meeting deck.

### What's new in v1.0.1

- **Audit trail:** every run records who ran it, the app version, the settings used and a fingerprint of every input file, in the log and on two new workbook sheets (Run details, Decisions log). Every HQ decision and every settings change is logged.
- **Clearer guidance** when the app can't process a file (error 26), and step-by-step Mac instructions.
- No change to any rule or threshold: v1.0.0 results are unchanged.

### Download and run (Windows, no Python needed)

1. Under **Assets** below, click **BranchReportConsolidator-v1.0.1-windows.zip** (about 34 MB). Not "Source code": that is the raw code and needs Python.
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
- **Email drafts:** one ready-to-send email per branch to chase, saved as Outlook drafts (or .eml files). Nothing is sent automatically.
- **Outputs:** a consolidated Excel workbook with HQ accept/reject decisions, a Word note per branch, a PowerPoint flash deck.
- **Two ready-made setups** with example data: Kopi & Co (40-outlet café chain) and GreenBasket (24-store mini-mart chain). Same code, different settings file.
- **Make blank template:** the workbook branches fill in, with dropdowns and checks built from the same rules.
- Every release passes the automated tests and a self-test of the packaged app before it's attached here.

Built for AN6821 Office Process Automation with Python, MSc Business Analytics, NTU. All companies and data are fictional. © 2026 the AN6821 Kopi & Co project team. All rights reserved; see LICENSE.
