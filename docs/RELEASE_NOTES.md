## Branch Report Consolidator v1.0.0

Checks every branch's weekly Excel report against your business rules, consolidates what can be trusted, writes each branch a note saying exactly what to fix, and builds the meeting deck.

### Download and run (Windows, no Python needed)

1. Download **BranchReportConsolidator-v1.0.0-windows.zip** below and unzip it.
2. Double-click **BranchReportConsolidator.exe**. If Windows says "Windows protected your PC", click **More info › Run anyway** (the app isn't code-signed).
3. It opens on an example week. Press **Validate**, then **Build all three**.

Mac or Linux: download the source code below and run `./run_mac_linux.sh` (needs Python 3.11+).

### What's in it

- Up to 26 rules: wrong week, old template, unknown item codes, impossible hours, stock that doesn't add up, unreported food-safety incidents, and a safety net that sets aside anything the app can't read.
- Outputs: a consolidated Excel workbook with HQ accept/reject decisions, a Word note per branch, a PowerPoint flash deck.
- Two ready-made setups with example data: **Kopi & Co** (40-outlet café chain) and **GreenBasket** (24-store mini-mart chain). Same code, different settings file.
- **Make blank template:** the workbook branches fill in, with dropdowns and checks built from the same rules.
- Every release passes the automated tests and a self-test of the packaged app before it's attached here.

Built for AN6821 Office Process Automation with Python, MSc Business Analytics, NTU. All companies and data are fictional.
