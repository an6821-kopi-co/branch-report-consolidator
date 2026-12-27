# Branch Report Consolidator

[![tests](https://github.com/an6821-kopi-co/branch-report-consolidator/actions/workflows/tests.yml/badge.svg)](https://github.com/an6821-kopi-co/branch-report-consolidator/actions/workflows/tests.yml)
[![latest release](https://img.shields.io/github/v/release/an6821-kopi-co/branch-report-consolidator)](https://github.com/an6821-kopi-co/branch-report-consolidator/releases/latest)
[![downloads](https://img.shields.io/github/downloads/an6821-kopi-co/branch-report-consolidator/total)](https://github.com/an6821-kopi-co/branch-report-consolidator/releases)

**Does your head office collect the same Excel report from every branch, every week, and check it by hand?** This app checks all of them in seconds, combines what can be trusted, tells each branch exactly what to fix, and builds the meeting deck.

![Validating a week of 40 café outlets, drilling into one outlet's problems, then switching to the mini-mart chain](docs/img/demo.gif)

## Try it in one minute (Windows, no Python needed)

1. Open the [latest release](https://github.com/an6821-kopi-co/branch-report-consolidator/releases/latest) and, under **Assets**, click **`BranchReportConsolidator-v1.2.2-windows.zip`** (about 69 MB). Not "Source code": that is the raw code and needs Python.
2. Right-click the downloaded zip › **Extract All…** › **Extract**, then open the **`BranchReportConsolidator`** folder it creates.
3. Double-click **`BranchReportConsolidator.exe`** (if Windows hides file endings, it shows as `BranchReportConsolidator`, type **Application**). If Windows says "Windows protected your PC", click **More info**, then **Run anyway**: the app isn't code-signed, and it asks only the first time.
4. The app opens on an example week. Press **Validate**, look through the tabs, which also builds the Excel workbook, the Word notes, the PowerPoint deck and the follow-up tracker (the **Open** buttons open them). On **Outlet status**, double-click an outlet to see each of its mistakes inside the app, in its own sheet with the cell marked.

### Verify your download

Before running an app from the internet, check it is the file we built. Every release lists the SHA-256 fingerprint of the zip and of the `.exe` in its notes and in **`SHA256SUMS.txt`** under Assets.

1. Open PowerShell in the folder with the file (in File Explorer, type `powershell` in the address bar and press Enter).
2. Run `Get-FileHash .\BranchReportConsolidator-v1.2.2-windows.zip` (or, after extracting, `Get-FileHash .\BranchReportConsolidator.exe`).
3. The `Hash` shown must match the line for that file on the release page, character for character (capitals don't matter). If it doesn't, delete the file and download it again from the release page; don't run it.

What this proves, and what it doesn't: a matching hash proves your copy is byte-for-byte the one published on the release page. It relies on the release page itself being genuine, which is why each build also carries a **build attestation**: a record, signed by GitHub, that the files were built by this repository's release workflow from the tagged source code. Anyone with the GitHub CLI can check it with `gh attestation verify BranchReportConsolidator-v1.2.2-windows.zip -R an6821-kopi-co/branch-report-consolidator`. The `.exe` is not code-signed with a paid certificate, so Windows SmartScreen still asks the first time. Inside the app, **About / verify** shows the build's SHA-256, which is also recorded with every run; that is for tracing which build produced a report, not a security check, because a tampered copy could display anything.

**Mac** (no `.exe` on Mac; the app runs from the code):

1. Install [Python 3.11+ from python.org](https://www.python.org/downloads/). 
2. On the [latest release](https://github.com/an6821-kopi-co/branch-report-consolidator/releases/latest), download **Source code (zip)** and double-click it to unzip.
3. Open **Terminal** (Applications › Utilities), type `cd ` with a space after it, drag the unzipped folder into the Terminal window, and press Return.
4. Type `bash run_mac_linux.sh` and press Return. The first start sets itself up in about a minute; after that it opens straight away.

**Linux, or Windows from the code:** install Python 3.11+, download the source the same way, then run `bash run_mac_linux.sh` (Linux) or double-click `run_windows.bat` (Windows).

## Is this for you?

If someone in your organisation copies numbers out of dozens of Excel files before a weekly meeting, yes.

| Who | Their weekly Excel return |
| --- | --- |
| Restaurant and café chains | Wastage, staff hours, stock counts, incidents |
| Retail and convenience chains | Write-offs, staffing |
| Franchise groups | The same return from every franchisee |
| Clinics, care homes, campuses | Rosters, supplies, incident logs |

It comes with **two ready-made setups**, each with example data, so you can see it working before changing anything:

| Setup | What the branches send | Rules checked |
| --- | --- | --- |
| **Kopi & Co**, a 40-outlet café chain | Cover, wastage log, staff hours, stock take, incidents | All 26 |
| **GreenBasket**, a 24-store mini-mart chain | Cover, wastage log, staff hours | The 18 that apply (no stock take or incidents) |

Both are fictional. Switch between them with **Open an example**. The mini-mart runs on exactly the same code as the café: only its settings file differs, which is the point. Your organisation would be a third settings file.

## What it does

- **Checks** every file against up to 26 business rules: wrong week, old template, unknown item codes, impossible hours, stock that doesn't add up, unreported food-safety incidents.
- **Consolidates** what can be trusted. Suspect rows stay visible but uncounted until HQ accepts or rejects them; the app never edits a branch's file.
- **Shows each mistake where it is.** Select an issue and the app shows the branch's own sheet around it, with the bad cell marked, the rule broken and what the branch must do, without opening the file. Held rows can be accepted or rejected right there: HQ confirms each one, and the app records it in the workbook, re-checks the week and logs who decided what, when, on which version of the row.
- **Reports**: an Excel workbook with every exception linked to its row, a Word note for each branch, and a PowerPoint flash deck for the meeting.
- **Gives every branch feedback, every week.** Each branch's note says what to fix, then shows its week against the chain median and its quarter among the branches, its targets, and its last 8 weeks as charts, with the trend in plain words. Targets are HQ's, branch by branch: the app suggests each branch's own 8-week average in grey, and HQ types the target it wants.
- **Spots the unusual.** Statistics (no AI model) flag figures that pass every rule but stand out: a branch whose staff hours, wastage or stock result is far from the other branches this week, or from its own recent weeks. Each is a question for HQ, never an error. In testing it caught one branch's staff hours inflated by 30% in 10 runs out of 10 and wastage inflated by 50% in 9 of 10, where no rule caught any of them, and it stayed silent on normal weeks.
- **Follows up.** Every run updates a tracker of which branches are late, still missing past the deadline, or owe a corrected file, and which branches keep having problems. One button emails every branch its note. Clean branches are emailed automatically through HQ's Outlook once HQ confirms the batch; any branch with something to fix gets a draft that HQ checks and sends. Never twice, never to a placeholder address, and every email is logged.
- **Leaves an audit trail.** Every run logs who ran it, the app version, a fingerprint of the settings used and of every input file (targets included), each outlet's result, every HQ decision, every target change and every email, plus the SHA-256 of the app build itself. The workbook repeats this on its Run details and Decisions log sheets, so any figure can be traced to the exact files and rules that produced it.
- **Hands out the template.** **Make blank template** writes the workbook branches fill in, built from the same rules it will be checked against: dropdowns for every list, the item codes, and number and date checks, so fewer mistakes reach HQ in the first place.

| Output | What's in it |
| --- | --- |
| Consolidated workbook (Excel) | An outlet summary with live formulas, every exception linked to its row, all usable rows with held ones highlighted, and an HQ decision column the app reads back on the next run |
| Branch notes (Word) | One per branch: its status, its week against the chain, and exactly what to fix |
| Flash deck (PowerPoint) | The week in five numbers, whether the data can be trusted, rankings, escalations, the trend and this week's actions |
| Unusual patterns (in the workbook and the app) | Each figure that stands out, what it was compared with, how unusual (modified z-score) and the question to ask the branch |
| Follow-up tracker (Excel) | What to chase today, most overdue first; every branch's received time against the deadline, resends and when each problem was cleared; branches with repeat problems |
| Emails | One per branch with its note attached: clean branches sent automatically after HQ confirms (Outlook); missing file, please resend and entries to correct saved as drafts for HQ to check; all logged in email_log.csv |
| targets.xlsx | HQ's target for each branch and measure, next to the app's suggestion (the branch's own 8-week average, in grey) |

Examples of each are in [`examples/sample_output`](examples/sample_output). The [user guide](USER_GUIDE.md) walks through a full week, including how HQ accepts or rejects held rows.

<p>
<img src="docs/img/deck_five_numbers.png" width="49%" alt="Flash deck: the week in five numbers">
<img src="docs/img/deck_wastage.png" width="49%" alt="Flash deck: the ten outlets with the highest wastage">
</p>

![Issue viewer: KC34's held stock-take row in its own sheet, the opening quantity marked in red, with what to do and HQ's Accept and Reject](docs/img/app_issue_viewer.png)

![Follow-up tab: what to chase today, with the deadline, resend dates and repeat branches](docs/img/app_followup.png)

## Use it for your own organisation

Interested in using it for real? This is how it adapts:


A setup is one settings file, `config.yaml`. Copy [`setups/minimart.yaml`](setups/minimart.yaml) as a starting point and change:

- the organisation's name, the template version and the file-name prefix branches use;
- the sheet names and the Cover labels;
- the allowed values (categories, reasons, roles, absence codes);
- the thresholds, the severity of each rule, and the wording of each fix in the branch notes;
- the submission deadline, how long branches have to resend, and the wording of every email.

Put it in your data folder as `config.yaml` and the app uses it for that folder (otherwise the main `config.yaml` applies). Then press **Make blank template** and send the result to your branches.

What a setup can't change yet: the column headings inside each sheet, and the four kinds of sheet (wastage, staff hours, stock take, incidents). A return with different columns needs a code change; [the developer notes](docs/DEVELOPER.md) say where.

## How we know it works

The sample-data generator plants known errors and records each one in an answer key, so every test can check the app's findings exactly.

- Every pair of the 22 error types planted together in one file (231 pairs), and every error followed next week by each stock-take state (138 sequences): all caught.
- Every threshold tested exactly on the line and just past it (72 cases).
- Junk typed into random cells: every damaged row is flagged and the app never crashes.
- 20 random stress runs with half the files faulty: 100% of planted errors caught, no false alarms. The mini-mart setup passes the same check.
- Unusual patterns: one branch's staff hours inflated by 30% (no rule breaks) found 10 times in 10; nothing flagged on normal weeks.
- A blank template, filled in with a real branch's figures, gives exactly the same result as the original file.
- Every Windows release is built by GitHub Actions and must pass a self-test (both examples validated, every output, the tracker and the email drafts built) before it is attached.

Run the tests yourself with `python -m pytest -q`.

## What's in this repo

```
app.py               desktop app
run_windows.bat      start from the code on Windows (run_mac_linux.sh on Mac or Linux)
gui_logic.py         the app's logic, separate from the window
validate.py          the rules and KPIs; also a command-line tool
outputs.py, deck.py  the workbook, branch notes and flash deck
template.py          the blank workbook branches fill in
generate_data.py     sample data with planted errors (+ tier2.py, tier3.py)
anomaly.py           unusual-pattern statistics (no AI model)
insights.py          branch targets, 8-week trends and the charts in each note
evaluate.py          scores the validator against the answer key
config.yaml          Kopi & Co's rules
setups/minimart.yaml GreenBasket's rules
tests/               automated tests
packaging/           builds the Windows app
examples/            example weeks for both setups, and the outputs they produce
docs/                developer notes and images
```

## About

Built for **AN6821 Office Process Automation with Python**, MSc in Business Analytics, Nanyang Technological University (2026). Kopi & Co, GreenBasket and all their data are fictional.

**Contributors**

- Jingzhan Chan ([@jingzhanchan-hub](https://github.com/jingzhanchan-hub))

## Team

Built by the AN6821 Project Group 8 (MSc Business Analytics, NTU, 2026):

| Member | GitHub |
| --- | --- |
| Chan Jingzhan | [@jingzhanchan-hub](https://github.com/jingzhanchan-hub) |
| Adeline Yeo | [@Adeyeoo](https://github.com/Adeyeoo) |
| Nicholas Tan | [@coqa1sn-cmd](https://github.com/coqa1sn-cmd) |
| Wang Yang | [@yangbalu-wang](https://github.com/yangbalu-wang) |
| Miao Yuxuan | [@yuxuanm1ao](https://github.com/yuxuanm1ao) |


© 2026 the AN6821 Project Group 8. All rights reserved: you may download and run the app to try it, but not reuse or redistribute the code without permission. See [LICENSE](LICENSE).
