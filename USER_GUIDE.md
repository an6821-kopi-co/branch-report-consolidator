# User guide

For the HQ analyst who runs the weekly consolidation. It takes about five minutes to read.

## 1. Install (once)

**Windows, no Python needed:** on the project's [Releases page](https://github.com/an6821-kopi-co/branch-report-consolidator/releases/latest), under **Assets**, download `BranchReportConsolidator-v1.2.2-windows.zip` (not "Source code"). To check it is genuine, see *Verify your download* in the README. Right-click it › **Extract All…** to somewhere you can save files (Documents or Desktop, not Program Files), open the `BranchReportConsolidator` folder and double-click `BranchReportConsolidator.exe` (shown as `BranchReportConsolidator`, type **Application**, if Windows hides file endings). If Windows says "Windows protected your PC", click **More info**, then **Run anyway**: the app isn't code-signed, and it asks only the first time. Keep the files in that folder together.

**From the code (Windows, Mac or Linux):**

1. Install Python 3.11 or later from python.org. On Windows, tick **Add Python to PATH** during setup.
2. Download this project (the green **Code** button, then **Download ZIP**) and unzip it.
3. **Windows:** double-click **`run_windows.bat`**.
   **Mac or Linux:** open **Terminal**, type `cd ` (with a space), drag the unzipped folder into the window and press Return, then type **`bash run_mac_linux.sh`** and press Return. On a Mac, use Python from python.org: the built-in one is usually too old.

   The first start sets up everything it needs in about a minute; after that it opens straight away.

The app opens on a built-in example week, so you can try it before using your own files. **Open an example** switches between the two ready-made setups: Kopi & Co (a café chain) and GreenBasket (a mini-mart chain).

## 2. Each week: set up the folder

Put the week's files in one folder, laid out like this:

```
<this week's folder>/
    outlet_master.xlsx           the list of outlets
    item_master.xlsx             stock items and unit costs
    POS_export_<YYYYMMDD>.xlsx   daily sales from the till system
    recipes.xlsx                 menu and recipes (for the stock-take checks)
    POS_items_<YYYYMMDD>.xlsx    items sold per outlet (for the stock-take checks)
    targets.xlsx                 optional: HQ's targets for each branch (section 7)
    outlet_files/
        OPS-KC01-20261122.xlsx   one workbook per outlet, named OPS-<outlet code>-<week-ending date>
        ...
```

Keep earlier weeks' outlet files in `outlet_files` too: the app compares each opening stock with last week's closing count, and each branch's note shows its last 8 weeks. The app keeps a cache of earlier weeks' figures in `_history` so it doesn't re-check them every time; a week is re-checked automatically if any of its files or the rules change.

`recipes.xlsx` and `POS_items_…` are only for the stock-take and incident checks. Without them the app checks the Cover, wastage and staff hours, as in the mini-mart example. A folder may also hold its own `config.yaml`: then the app uses those rules for that folder (section 7).

**Giving branches the template.** **Make blank template...** (top right) writes the workbook branches fill in, using the rules for the chosen folder: the right sheets and headings, dropdowns for every list and item code, number and date checks, and the current template version already on the Cover. For a stock take, every stock item is listed so the branch only types the counts. Send it out whenever the rules or the item list change.

No real data yet? The app opens on a built-in example week, and **Generate sample data...** makes more test weeks.

## 3. Validate

1. Start the app: double-click `BranchReportConsolidator.exe` if you downloaded the Windows app, or `run_windows.bat` (Windows) / `bash run_mac_linux.sh` in Terminal (Mac or Linux) if you are running from the code.
2. **Input folder:** choose this week's folder. The line underneath shows OK or MISSING for each input. Fix anything MISSING before going on.
3. **Week ending:** the app fills in the newest Sunday it finds. Change it if you need an earlier week.
4. Press **Validate** (or Ctrl+R). A progress bar moves through the files; 40 outlets take a few seconds.

## 4. Read the results

**Summary** shows how many outlets sent a file and how many are OK, provisional or blocking, plus the chain's wastage and productivity.

**Outlet status** lists every file, coloured by status (the legend above the list says what each colour means). Type in **Find** to narrow the list to an outlet. Double-click an outlet, select it and press Enter, or press **View this outlet's issues** to open its exceptions with the first one shown in the issue viewer.

| Status | Meaning | What happens to its figures |
| --- | --- | --- |
| OK | No problems, or warnings only | Counted |
| Provisional | Some rows are held for review | Counted, except the held rows |
| Blocking | The file can't be trusted (wrong week, old template, missing sheet, or too many held rows) | Left out until the outlet resends it |
| Missing | No file received | Left out |

**Exceptions** lists every problem found. Filter by severity, error, outlet or any text.

**The issue viewer** (below the list) shows the selected problem inside the app, so you don't have to find and open the outlet's file:

- the rule broken, what the app found and what the outlet must do;
- a read-only copy of the outlet's sheet around the problem row, with Excel row numbers and column letters, the row shaded and the cell(s) the rule is about in red;
- **Previous issue / Next issue** (or the arrow keys) to step through the list;
- **Open in Excel at this cell**, for when you want the whole file (on Windows it opens read-only on that sheet and cell).

File-level problems (wrong week, old template, missing file) have no cell to show; the viewer says what to do instead. The viewer only reads the outlet's file; it never changes it.

| Severity | Meaning |
| --- | --- |
| Blocking | The whole file is set aside |
| Held for review | The row is shown but not counted until you decide |
| Warning | Counted, but worth a look (for example, wastage above 3% of sales). Food-safety incidents and serious incidents with no action are marked for the area manager |

## 5. The outputs

**Validate builds everything in the same step:** the exceptions report, the consolidated workbook, every outlet's note, the flash deck and the follow-up tracker, all from the same run. The buttons **Open workbook**, **Open outlet notes** and **Open flash deck** only open them. Everything goes to the **Reports to** folder (by default `reports` inside this week's folder).

**They can't fall out of step.** The line under the buttons says **✓ Outputs up to date (run …)**. If anything they depend on changes afterwards (an outlet resends a file, you save decisions in the workbook, edit `targets.xlsx` or change a setting), within a few seconds it turns red and says what changed. You don't have to act on it: pressing any Open button or **Email branches** validates again and rebuilds everything first, so nothing is ever opened or emailed from out-of-date results. **Rebuild all** does it on demand. If one of the outputs is open in Excel, Word or PowerPoint, the app refuses and changes nothing until you close it, so you never end up with half the files updated.

| File | Use it to |
| --- | --- |
| `consolidated_<date>.xlsx` | Review the week and decide on held rows |
| `notes_<date>/<outlet>_<date>.docx` | Email each outlet its feedback: what to fix, then its week against the chain median and its targets (table and chart), its quarter among the branches, and its last 8 weeks (chart and trend in plain words) |
| `flash_deck_<date>.pptx` | Present at the weekly meeting |
| `exceptions_<date>.xlsx` | Keep a plain list of every exception |

## 6. Decide on held rows

**In the app (quickest).** Select a held row on the **Exceptions** tab. Under the viewer, press **Accept (count it as entered)** or **Reject (leave it out)**, and confirm. The app records the decision in this week's consolidated workbook (the same HQ decision column described below), validates again and rebuilds everything downstream: the exceptions report, the workbook, every outlet note, the deck and the follow-up tracker, so the totals, colours and Decisions log update straight away. If that outlet's email for this week was already made, the app offers to make it again with the updated note; the earlier draft is replaced (kept in `superseded/` for `.eml`, or moved to Deleted Items in Outlook) so the old note can't be sent by mistake. **Clear decision** undoes it. Every decision made in the app is also written to `hq_decisions_log.csv` in the reports folder: when, by whom (your Windows login), which file, sheet and row, the decision and the one before it, and the row's values fingerprint. If any output (the workbook, exceptions report, a note or the deck) is open in Excel, Word or PowerPoint, the app refuses and records nothing; close it and try again. Only held rows in files that are consolidated take a decision; blocking files must be resent by the outlet.

**In Excel.**

1. Open `consolidated_<date>.xlsx`. On a data sheet (Wastage, Manpower, Stock take or Incidents), filter **Status** to **Held for review**. Or start from the **Exceptions** sheet and click **Go to** to jump to a row.
2. In **HQ decision**, choose:
   - **Accept** to count the row as entered (for example, you've confirmed a genuine 17-hour shift).
   - **Reject** to leave it out.
3. Save and close the workbook, keeping its name and folder. The app notices within a few seconds and marks the outputs out of date; press **Validate** (or any Open button) and every output is rebuilt with your decisions.

Some held rows can't be accepted. A quantity typed as text ("2kg") or an unknown item code has no number to count, so it stays held until the outlet fixes it; the note tells the outlet how. If an outlet resends a file and a row has changed, your earlier decision on that row is ignored, so it's never applied to the wrong figure.

## 7. Follow up with branches

Every Validate also updates **`follow_up_tracker.xlsx`** in the reports folder and the **Follow-up** tab.

- The line at the top gives this week's deadline (by default Monday 12:00 after the week ends), how many branches were late, how many are still missing past the deadline, and how many must correct and resend.
- The table lists what to do now, most overdue first: **Chase for the file**, **Send note** (a corrected file is due by a date), **Await** (the email has gone; waiting until the due date), or **Chase** (the due date has passed).
- **Repeat branches** are late, missing or blocked in two or more recent weeks. A call usually works better than another email.

Press **Email branches** to email every branch, each with its Word note attached:

| Branch | Email | Sent by |
| --- | --- | --- |
| Nothing to fix (OK) | Acknowledgement with this week's headline figures and targets | **The app, automatically** (see below) |
| Entries on hold (Provisional) | Entries to correct, note attached | Draft: HQ checks and sends |
| File can't be used (Blocking) | Please resend, note attached | Draft: HQ checks and sends |
| No file, deadline passed | Reminder, with the file name to use | Draft: HQ checks and sends |

**Clean branches are emailed automatically; anything with an error waits for you.** Before sending, the app shows which clean branches it will email and asks you to confirm (No = keep them all as drafts). It only sends:

- through your own Outlook on Windows (no password is stored anywhere); with `.eml` files nothing is sent;
- to a real-looking address: placeholder addresses such as the examples' `@kopi-co.example` are never sent, so the examples stay drafts;
- once per branch per week: pressing the button again never sends a second copy.

Making the emails again (after a decision or a resent file) replaces this app's earlier unsent drafts for those branches, so only the up-to-date note can go out. Emails always attach notes from the latest run: if anything changed, the app validates and rebuilds first.

Everything else goes into your Outlook **Drafts** folder (or `.eml` files in `email_drafts_<date>`): check each one, then press Send. Every email, sent or drafted, is recorded in **`email_log.csv`** in the reports folder with the run ID and who ran it. Addresses come from the **Manager email** column of `outlet_master.xlsx`. To stop automatic sending, untick **Send clean branches' emails automatically** in Settings; to email only branches that must act, untick **Also email branches with nothing to fix**.

### Targets for each branch

Targets are set by HQ, branch by branch. The app only suggests them.

1. Validate a week, then press **Targets sheet...** on the Follow-up tab. It writes `targets.xlsx` in the data folder.
2. The **grey** columns are the app's suggestion: each branch's own average over its last 8 usable weeks. They are never used as targets.
3. Type HQ's target in the **HQ target** column next to each suggestion (copy the suggestion across, or set your own), and fill in **Set by** and **Set on**. Wastage and food cost targets are a maximum; sales per labour hour is a minimum. Leave a cell blank for no target.
4. Save and close. The app marks the outputs out of date; the next Validate, Open or Email rebuilds the notes with the targets. Each note now shows the target and whether it was met, this week and over the last 8 weeks.

Pressing **Targets sheet...** again refreshes the suggestions and keeps everything HQ typed. Entries that aren't numbers, are out of range or name an unknown outlet are ignored and listed in the log. Every run fingerprints `targets.xlsx` and logs each target that changed since the last run.

When a branch resends, save the new file over the old one in `outlet_files`. The app flags it within seconds; press Validate (or just carry on: the next Open or Email refreshes everything). The tracker counts the resend (Versions) and records when the problem cleared.

**Received time.** A file is late if it was received after the deadline. By default "received" is the **Submitted on** date and time on the file's Cover. If your files are saved straight from email or a shared drive, set **Received time comes from** to **file** to use the time the file was saved into the folder instead.

## 8. Unusual patterns

The **Unusual patterns** tab (and the sheet of the same name in the consolidated workbook) lists figures that pass every rule but stand out:

- **compared with other branches this week**, or
- **compared with the branch's own recent clean weeks** (at least two earlier weeks in the folder with no exceptions for that branch).

It looks at wastage (% of sales), sales per labour hour, food cost (% of sales) and unexplained stock use. Each line gives the figure, what it was compared with, how unusual it is (a modified z-score; above 3.5 counts as unusual) and a question to ask the branch. **Nothing here changes a status or a total**: these are questions, not errors. A figure a rule has already flagged is not repeated here, and figures from blocked files or with open holds take no part.

The settings are under `anomaly:` in `config.yaml` (switch it off with `enabled: false`).

## 9. Change the rules

The **Settings** tab has two pages. **Thresholds** changes the limits: the wastage warning level, the longest allowed shift, and so on. Values outside sensible ranges are refused, and thresholds a setup doesn't use are greyed out. The previous settings are kept as `config.yaml.bak`. Changes apply from the next Validate. The heading on the tab shows which `config.yaml` you are editing.

**Deadline and emails** sets the day and time files are due, how many days branches have to resend, where "received" comes from, Outlook drafts or `.eml` files, and the name emails are signed with. The wording of each email is under `email:` in `config.yaml`; words in braces such as `{outlet_name}` or `{resend_by}` are filled in for each branch.

Which rules apply: if the data folder has its own `config.yaml`, that one; otherwise the main `config.yaml` beside the app. The mini-mart example carries its own.

Everything else (the organisation's name, sheet names, Cover labels, file-name prefix, allowed values, error names, the wording in branch notes, who escalations go to) is in `config.yaml`. Open it with **Open config.yaml** on the Settings tab. Keep a copy before editing. To set up another organisation, copy `setups/minimart.yaml` into its data folder as `config.yaml` and edit it. The column headings inside each sheet are fixed in this version.

## 10. If something goes wrong

| What you see | What to do |
| --- | --- |
| MISSING under the folder | Put the named file in the folder, or choose the right folder |
| "… is not a Sunday" | Enter the week-ending Sunday, for example 2026-11-22 |
| "Can't overwrite … it is probably open in Excel" | Close the file in Excel, Word or PowerPoint and try again |
| An outlet shows as Missing but you have its file | Check the file name (`OPS-<code>-<YYYYMMDD>.xlsx` for Kopi & Co, `STR-…` for GreenBasket) and the week on its Cover sheet; a misnamed file is still read but flagged |
| A draft has no address | Add the branch's address to the Manager email column of `outlet_master.xlsx` |
| "Outlook couldn't make the drafts" | Open Outlook and try again, or set Email drafts to **eml** on the Settings tab |
| "Windows protected your PC" when starting the .exe | Click **More info**, then **Run anyway**. The app isn't code-signed |
| Error 26: "The app failed on this file" | The file is set aside so it can't distort the figures. Its detail says what to do: check the file opens and uses the current template, then ask the outlet to resend. If the resent file fails too, send it with `logs/app_<date>.log` (the detail gives the run ID) to the app's maintainer |
| Mac or Linux: "permission denied" | Start it with `bash run_mac_linux.sh`, not `./run_mac_linux.sh` |
| Mac: "Python 3.11 or later is needed" or "This Python has no tkinter" | Install Python from python.org (not the Mac's built-in Python or Homebrew's), then run the command again |
| Anything else | Check the **Log** tab, then `logs/app_<date>.log` in the app's folder |

The app only reads outlet files. It never changes them.

### The audit trail

Each run leaves a record, so any figure can be traced back to the files and rules that produced it:

- **The log** (`logs/app_<date>.log` in the app's folder, and the **Log** tab) starts every run with its run ID, the app version, the settings file used and its fingerprint, and who ran it. It then lists the input files (with a combined fingerprint), one line per outlet with its status and the rule numbers it broke, every HQ decision read and what happened to it, and how long the run took. Saving thresholds or deadline settings logs each value changed (old → new) and who changed it.
- **The consolidated workbook** repeats this: **Read me** shows the run ID and settings used; **Run details** lists every input file with its size, time and SHA-256 fingerprint; **Decisions log** lists every HQ decision read in that run (applied, ignored because the outlet changed the row, or not applicable).
- **HQ decisions made in the app** are also listed in `hq_decisions_log.csv` (reports folder), one line per click: when, who, the row, the decision, the previous decision and the row's fingerprint.
- **Which build ran:** the log and **Run details** record the app's own SHA-256 (**About / verify** shows it). This traces a report to the exact build. To check a download is genuine, follow *Verify your download* in the README.
- **The previous workbook** is kept as `consolidated_<date>.prev.xlsx` each time it is rebuilt, and the previous settings as `config.yaml.bak` each time they are saved.
