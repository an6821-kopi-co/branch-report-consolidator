# Developer notes

Design notes, rules and the test strategy for the Kopi & Co branch report consolidator. The front-page [README](../README.md) covers what the app does and how to run it; the [user guide](../USER_GUIDE.md) covers using it week to week.

| Module | What it does |
| --- | --- |
| `app.py` | Desktop window (tkinter): folder and week, input checks, progress bar, five tabs, output buttons |
| `gui_logic.py` | Everything the window needs that isn't drawing: input checks, week detection, thresholds, the run itself |
| `validate.py` | The 26 rules, KPIs, HQ decisions, crash guard and self-check; also a command-line tool |
| `outputs.py`, `deck.py` | Consolidated workbook, outlet notes (Word) and flash deck (PowerPoint) |
| `generate_data.py`, `tier2.py`, `tier3.py` | Fictional test data with planted errors and an answer key (`--no-answer-key` to leave it out; the app's Generate button always does); also the 5-file timing-test kit (command line only) |
| `evaluate.py` | Scores the validator against the answer key (recall, false positives, file status) |
| `template.py` | The blank workbook branches fill in, built from the same config the validator uses |
| `anomaly.py` | Unusual-pattern statistics: modified z-scores against other branches and against each branch's own history |
| `tracker.py`, `mailer.py` | Follow-up tracker across weeks (deadline, lateness, resends, repeat branches); emails to branches (clean ones sent automatically within guardrails, the rest drafted for HQ) and `email_log.csv` |
| `insights.py` | Branch targets (`targets.xlsx`: app suggests, HQ sets), 8-week history with a fingerprinted cache (`_history/`), quarters, plain-words trends and the two charts in each note (matplotlib) |
| `config.yaml` | Kopi & Co's rules: every rule, threshold, name and piece of wording |
| `setups/minimart.yaml` | GreenBasket's rules and its example-data catalogue: the second ready-made setup |
| `packaging/build_app.py`, `.github/workflows/release.yml` | The Windows app: PyInstaller build, self-test, zip, attached to each GitHub Release |

### How the code is documented

Every module opens with a docstring saying what it is for. Every function and class, tests included, has a docstring that says what it does and why it is done that way: the business rule it serves, the edge case it guards against, or the design choice and its trade-off (often in a "Why:" paragraph). Longer functions and modules are split into commented sections (`# ---------- ... ----------`) that say what each part is for. Comments explain reasons, not syntax.

## Setup

```
pip install -r requirements.txt
```

Run the tests with `python -m pytest -q`.

## The app (GUI)

```
python app.py                 # or: python app.py "C:\path\to\this week's folder"
```

1. **Input folder:** the folder with this week's files. It needs `outlet_master.xlsx`, `item_master.xlsx`, a `POS_export_*.xlsx` and an `outlet_files` folder. For the stock take and incident checks it also needs `recipes.xlsx` and a `POS_items_*.xlsx`.
   - The line under the folder says OK or MISSING for each input before you run, so a missing file gets a plain message, not a crash.
   - No data yet? **Generate sample data...** makes a full test set, or the 5-file timing-test kit, and switches the app to it.
2. **Week ending:** the app fills in the newest week it finds in the filenames. It refuses a date that isn't a Sunday.
3. **Validate (Ctrl+R):** checks every file against the 26 rules. A progress bar shows each file as it's checked, and the window stays responsive.
4. **The tabs:**

   | Tab | What it shows |
   | --- | --- |
   | Summary | Outlets that sent a file, status counts, escalations, chain wastage %, median sales per labour hour |
   | Outlet status | One coloured row per file with its KPIs. Double-click an outlet to see its exceptions. |
   | Exceptions | Every exception, filterable by severity, error, outlet or search text |
   | Settings | Edit the thresholds. Bad values are refused, comments in `config.yaml` are kept, and the previous file is saved as `config.yaml.bak`. |
   | Log | Everything that happened, also written to `logs/app_<date>.log` |

5. **Open exceptions report:** the same results in Excel (`reports/exceptions_<YYYYMMDD>.xlsx`). If the old report is still open in Excel, the app tells you to close it instead of failing.

The consolidated workbook, the outlet notes and the flash deck appear as greyed-out buttons until the outputs module is built.

## Outputs

Every validation (`gui_logic.full_run`) builds all of them, plus the exceptions report and the follow-up tracker, from the same run, and writes `outputs_<YYYYMMDD>.json`: the run ID and the size and modified time of every input (outlet files, masters, POS exports, `targets.xlsx`, the settings file, the consolidated workbook). `gui_logic.outputs_current` compares that stamp with the folder; the app checks every 3 seconds and shows "Out of date: …", and any Open button, **Email branches** or **Rebuild all** runs `full_run` first when it is stale. `full_run` refuses (nothing changed) while any output is open in Office. Each notes folder also has a `.built_from` stamp, so `mailer.plan` never attaches a note older than the latest run. None of it changes an outlet's file.

| Output | File | What's in it |
| --- | --- | --- |
| Consolidated workbook | `consolidated_<YYYYMMDD>.xlsx` | See below |
| Outlet notes | `notes_<YYYYMMDD>/<code>_<YYYYMMDD>.docx` | One per outlet (see below) |
| Flash deck | `flash_deck_<YYYYMMDD>.pptx` | 9 slides for the 10am meeting (see below) |

**What the consolidated workbook contains:**
- **Read me:** how to read the colours and make HQ decisions.
- **Outlet summary:** KPIs per outlet, coloured by status, with a chain row of live Excel formulas.
- **Exceptions:** every exception, each with a link to the exact row.
- **Wastage, Manpower, Stock take, Incidents:** every row from every usable file. Held rows are amber and yellow rows are warnings. Each row has an In KPIs column and an HQ decision dropdown.
- **Not consolidated:** blocked and missing outlets, with what each must do.

**What each outlet note says:**
- the outlet's status, in plain words
- its week at a glance next to the chain
- a table of what was found and what to do, with the wording from `error_fixes` in `config.yaml`
- any escalations

**The flash deck's slides:** the week in five numbers, whether the data can be trusted, wastage, productivity, stock, escalations, the trend over the last weeks, and this week's actions. Charts are native PowerPoint charts. Provisional outlets are marked *, and blocked or missing outlets never appear in a chart.

**HQ decisions close the loop.**
1. Open the consolidated workbook and filter Status = Held for review.
2. Choose Accept or Reject in HQ decision, and save.
3. The app sees the saved workbook as a changed input; the next Validate, Open or Email reads the decisions back and rebuilds everything. (In the app, Accept / Reject does all three steps at once.)

**How a decision is applied:**
- **Accept** counts a row only if its values can be counted. HQ can vouch for a 17-hour shift or an out-of-week date, but can't turn "2kg" or an unknown item into a cost; those stay held until the outlet fixes them.
- **Reject** leaves the row out. Either way the item is resolved, so it no longer keeps the outlet Provisional.
- **A changed row voids its decision.** Each decision is tied to a fingerprint of the row (the hidden Row check column). If the outlet resubmits and the row has changed, the old decision is ignored, so it can't land on the wrong row.
- **Nothing is lost on rebuild.** The previous workbook is kept as `.prev.xlsx`.

**Design:**
- **tkinter** ships with Python, so there is nothing extra to install.
- **The validation runs on a worker thread**, so the window doesn't freeze. The worker only posts messages to a queue, and the window reads the queue every 100 ms. tkinter isn't thread-safe, so only the window's own thread touches widgets.
- **`gui_logic.py`** holds everything that isn't drawing the window: input checks, week detection, threshold checks and saving, the summary and the run itself. `tests/test_gui_logic.py` tests it without a screen.
- **`tests/test_app_smoke.py`** opens the real window and runs a validation. It needs a screen, so it runs only with `RUN_GUI_TESTS=1`:
  - Linux: `RUN_GUI_TESTS=1 xvfb-run python -m pytest tests/test_app_smoke.py`
  - Windows (PowerShell): `$env:RUN_GUI_TESTS=1; python -m pytest tests/test_app_smoke.py`
- **For the repo:** add `logs/`, `reports/` and `config.yaml.bak` to `.gitignore`.

## Run

```
# Timing-test kit: 5 outlet files, 6 planted errors, 1 clean file
python generate_data.py --mode kit --week-end 2026-11-22 --out timing_test_kit

# Full data set for the app: 40 outlets x 8 weeks (~320 files), ~15% with faults, Tier 2 stock take and Tier 3 incidents included.
# Each outlet gets its own wastage level and a direction (improving, steady or slipping) on a separate random stream,
# so notes have real trends; the kit is unaffected. The bundled examples are made exactly this way.
python generate_data.py --mode full --weeks 8 --fault-rate 0.15 --week-end 2026-11-22 --out sample_data
```

`--seed` (default 6821) makes runs repeatable: the same seed always produces the same files.

## Output

| Path | What it is |
| --- | --- |
| `outlet_files/OPS-<Code>-<YYYYMMDD>.xlsx` | One workbook per outlet: Cover, Wastage log, Manpower hours, and (full mode) Stock take and Incidents |
| `item_master.xlsx` | 48 items with code, category, unit and unit cost |
| `POS_export_<YYYYMMDD>.xlsx` | Daily net sales and transactions for every outlet |
| `POS_items_<YYYYMMDD>.xlsx` | Full mode: product mix (menu item and quantity sold per outlet per day) |
| `recipes.xlsx` | Full mode: 34-item menu with prices, a recipe per item (ingredient, quantity, unit) and the sources used |
| `_facilitator_only/answer_key.xlsx` | Planted errors (file, sheet, Excel row, error #, severity) and the correct KPIs |
| `master_consolidation_BLANK.xlsx`, `timing_log.xlsx` | Kit mode only: what testers fill in |

## Timing-test kit: planted errors

| File | Error # | Severity |
| --- | --- | --- |
| OPS-KC03 | 4 Old template version | Blocking |
| OPS-KC11 | 14 No manpower rows on a trading day | Held for review (manpower KPIs provisional) |
| OPS-KC18 | 7 Unknown item code; 9 Blank wastage reason | Held for review; Warning |
| OPS-KC22 | 8 Quantity typed as text; 11 Wastage above 3% of sales | Held for review; Warning |
| OPS-KC27 | None (clean) | |

## Design notes

- **All rules live in `config.yaml`:** columns, allowed values, thresholds and severities. The validator will read the same file, so pointing the tool at another department's Excel return means editing config, not code.
- **KPIs follow the severity rule locked on 23 Nov.** Rows held for review are kept but not counted: wastage #7, #8 and #10, and manpower #12 and #13. If more than 10% of the rows on any sheet are held, the file escalates to Blocking.
- **Benchmark ranges.** Wastage is 3–8% of food cost (published range 4–10%). Sales per labour hour is S$45–60, which puts labour at about 28–32% of sales.
- **Threshold for #11.** It is set at 3% of POS sales, roughly 10% of food cost at a 30% food-cost ratio. The scenario doc said 10% of sales, which no real café would reach, so the doc should be corrected.
- **Tier 2 runs on its own random stream.** Switching it on never changes a Tier 1 value, so the timing-test kit (which has no stock take) stays identical. A test checks this.
- **Tier 3 has its own random stream too**, so adding incidents changed no Tier 1 or Tier 2 value.

## Tier 2: recipe-based stock take

**The idea.** For each stock item:
- theoretical usage = recipe quantity × items sold (from the product-mix export)
- actual usage = opening + received − closing count
- unexplained = actual − theoretical − logged wastage

A large unexplained gap points to unlogged waste, over-portioning or theft.

**Menu and recipes.** There are 34 menu items, with recipes that reference the 48 stock items, so each ingredient carries its own unit cost.
- Portions follow published barista guides: an 18 g double shot, about 220 ml of milk in a latte, less in a flat white or cappuccino.
- Prices follow Singapore cafés: S$6.50 for a latte, S$4 for a croissant, S$9.50 for a quiche.
- Sources are on the `Sources` sheet.
- Bakery and prepared food are bought in from a central kitchen, one piece per serving.

**Stock moves consistently across weeks.**
- Each week's opening equals last week's closing count.
- Deliveries top stock back up to a par level.
- A normal week has 0.3–1.2% of sales as unlogged loss.

**Food cost results.**
- Theoretical food cost comes out at about 21% of sales and actual at about 23%.
- That is coffee-heavy (44% of revenue), which keeps it at the low end of the café range. The #19 band (15–35%) is set to suit.
- Stock item costs come from the Tier 1 item master, which is fixed so the kit can't change, so this level is a consequence of that, not a target.

| # | Planted fault | Check | Severity |
| --- | --- | --- | --- |
| 16 | Opening ≠ last week's closing | Reads last week's file in the same folder | Held for review |
| 17 | Closing count > opening + received | Row arithmetic | Held for review |
| 18 | Item not counted (closing blank) | Blank cell | Held for review |
| 19 | Delivery notes keyed in twice | Actual food cost % outside 15–35% | Warning |
| 23 | Unlogged loss of ~3.5% of sales (and every #19) | \|unexplained\| > 2% of sales; clean weeks reach at most ~1.3% | Warning |
| 24 | POS sold "Festive special" (M99), which has no recipe | Product mix vs recipe master | Held for review |

Two design rules:
- **Held stock rows are left out of both sides.** A held row is excluded from actual and from theoretical usage, so a bad count can't distort the variance.
- **A #17 count isn't charged twice.** When last week's closing count was impossible (#17), this week's opening inherits it. That item is left out of this week's food-cost maths, not flagged again.
- **History is found by Cover, not only by name.** If last week's file had a bad name (#1), HQ still holds it. So the validator finds it by outlet code and week on the Cover sheet.

## Tier 3: incidents

Each outlet logs the week's incidents: date, time, type, severity 1–3, description, action taken, who it was reported to, and whether it is closed. The fields follow common restaurant incident forms (Typeform, Toast).

The generated data has 0–3 incidents per outlet-week. They are mostly customer complaints and equipment faults, and mostly severity 1. In clean data a severity-3 incident always has an action. Clean data has no food-safety incidents: they are rare in practice and each one must be escalated, so every one in the data is a planted #21.

| # | Planted | Rule | Severity | Escalate to |
| --- | --- | --- | --- | --- |
| 20 | Severity-3 incident with the action left blank | Severity 3 and no action (blank or spaces only) | Warning | Area manager |
| 21 | A food-safety incident, even a handled one | Type is food safety | Warning | Area manager |

**#21 isn't a data error.** It is a real event that HQ must forward every time, so the Exceptions sheet has an **Escalate to** column (set in `config.yaml`).

**Escalations survive typos.** An unreadable incident row is held (#25), but it is still escalated if it might be serious. "Food Safety " with a capital and a trailing space, or a 3 typed as text, still triggers #21 or #20. A typo must never stop a serious incident reaching the area manager.

**Tier 3 goes with Tier 2.** Both belong to the full five-sheet template, so the validator expects an Incidents sheet whenever the stock take is in use. A missing Incidents sheet is #6. The timing-test kit used a reduced three-sheet Tier 1 template.

**File status** also shows each outlet's incidents, open incidents and escalations.

## Complexity

Each outlet-week is O(days × rows), about 40 wastage and 55 manpower rows. A full 3-week run writes about 120 files in a few seconds; the time goes almost entirely on openpyxl's file writes.

## Validator (Tiers 1–3)

```
python validate.py --in timing_test_kit --week-end 2026-11-22 --outlets KC03,KC11,KC18,KC22,KC27
python validate.py --in sample_data --week-end 2026-11-22
python evaluate.py --in sample_data
```

It writes `exceptions_<YYYYMMDD>.xlsx` with two sheets. **Exceptions** lists every problem with its file, sheet, Excel row, error #, severity and detail, colour-coded by severity. **File status** gives each outlet's status (OK, Provisional or Blocking), net sales, counted wastage and actual hours.

What it checks: all 26 errors, with severities read from `config.yaml`. Tier 2 and Tier 3 checks switch on automatically when `recipes.xlsx` and a `POS_items_*.xlsx` are in the input folder. Then **File status** also shows theoretical and actual food cost %, the unexplained variance, and incident counts.

Design rules worth knowing:
- **Cover-level checks run first.** Filename (#1), duplicate (#3), week (#5) and template version (#4) are reported even when the file is broken in other ways.
- **Rows aren't read in a broken file.** If the template is wrong (#4) or a sheet is missing (#6), the validator stops there, because row-level findings in such a file can't be trusted. The outlet resubmits, and the rest is caught then.
- **No productivity check on incomplete hours.** If a trading day has no hours (#14), sales per labour hour isn't judged (#15), because the missing day would inflate it.
- **Held rows stay visible but aren't counted.** Rows held for review are kept, but they are left out of wastage cost and hours. More than 10% of rows held on any sheet makes the file Blocking.

## Safety net: nothing unexpected passes as OK

Two new error numbers catch problems that no specific rule was written for.

| # | What it catches | Severity |
| --- | --- | --- |
| 25 | A value the validator can't interpret: text or TRUE in a number column, a non-date where a date belongs, a negative count, a shift over 16 hours, an absence code not on the list, an unknown or duplicated stock item, a stock item with no row | Held for review (row kept, not counted) |
| 26 | The validator itself failed on a file: a crash, or a failed self-check | Blocking |

The self-check runs after every validation and tests rules that must always hold:
- Every held row has a reason, and every row-level hold reason points at a real row.
- KPIs are real, non-negative numbers.
- No file is OK while it has a Held or Blocking exception.

A crash or failed self-check blocks only that file. The run carries on, and the exception tells the developer what failed.

**What the safety net can't do.** It catches inputs we didn't anticipate and failures we can detect. It can't catch a rule that is wrong but self-consistent, such as a threshold set at the wrong level. Only review against the business rules catches those.

Rule changes made with the safety net:
- **#10 also applies to manpower dates.** The damage test found that an out-of-week manpower date was never checked.
- **#13 also covers 0 hours on a rostered shift with no absence code.** That's an unexplained no-show.
- **Percentages are compared at 2 decimal places, as reported.** Float noise such as 35.000000000000004 can't flip a rule. Every rule is "more than", so a value exactly on the threshold isn't flagged.

## How we test

Random seeds can't show there are no bugs, so testing is systematic first and random second.

| Test file | What it proves | Size |
| --- | --- | --- |
| `test_pairs.py` | Every pair of fault types in one file, and every fault type followed next week by each stock-take state, is caught exactly. It also checks every requested fault was really planted. | 231 pairs + 138 two-week sequences |
| `test_boundaries.py` | Every threshold is tested exactly on the line and just past it, using hand-made files with exact arithmetic | 72 cases |
| `test_damage.py` | Junk in 42 random cells, Incidents included: the validator never fails and every damaged row is flagged | 126 cells over 3 seeds (1,290 in a one-off 43-seed run before Tier 3) |
| `test_gui_logic.py`, `test_app_smoke.py` | The app: missing inputs, week detection, bad thresholds refused, comments kept when saving, the report-open-in-Excel message, the progress bar; the smoke test drives the real window | 13 + 1 |
| `test_outputs.py` | Workbook rules (blocked files excluded, held rows amber and not counted, totals match the validator, every exception links to its row), the HQ decision round trip (Accept, Reject, a changed row), one note per outlet with its fixes, and the deck (sane numbers, blocked outlets never charted) | 9 |
| `test_validator.py` | The kit, a random 50%-faulty run (prints its seed if it fails), Tier 2 food cost vs the answer key, and the kit unchanged by Tier 2 | 4 |

**Checking that the tests themselves work.** We planted 21 deliberate bugs (6 of them in the Tier 3 rules) in the validator one at a time, such as changing "more than" to "at least", dropping a check, or removing the self-check. A test failed for every one.

**What the systematic tests found** that about 600 random seeds hadn't:
- **The coverage check caught pairs that are impossible by construction.** #6 removes the Manpower sheet, so #12 and #13 have no row to land on.
- **The coverage check also caught a hazard:** #14 could delete a row another fault had just been planted on. Whether that happened depended on the seed, and it is now fixed.
- **The damage test caught the unchecked manpower dates** (now #10).
- **It also caught two bugs in the test itself.** openpyxl silently ignores `value=None` in `ws.cell(...)`, and Excel turns a whole number in a date cell into a date.

### Results (24 Nov, Tiers 1–3)

| Data set | Planted errors caught | False positives | File status matches key |
| --- | --- | --- | --- |
| Timing-test kit (5 files, Tier 1 only) | 6 / 6 | 0 | 5 / 5 |
| Sample data, seed 6821 (117 files, ~15% faulty) | 29 / 29 | 0 | 116 / 116 |
| 20 stress runs, seeds 21–40 (4 weeks, 50% faulty) | 100% in every run (93–133 errors per run) | 0 | all match |
| Pair tests, seeds 6821 and 1–3 | all pairs and sequences | 0 | all match |

The validator's KPIs also match the answer key: food cost for 155 of 155 outlet-weeks, and incident counts for 116 of 116.

A content error planted in a file that #4 or #6 already blocks, or a #15 in a file with #14, is reported by `evaluate.py` as "masked" rather than missed, following the design rules above.

`python -m pytest -q` runs all the tests (the GUI smoke test is skipped unless `RUN_GUI_TESTS=1`) in about 4 minutes. To run a single file: `python -m pytest -q tests/test_boundaries.py`.

## Setups: one engine, several organisations

`validate.load_config(folder)` reads the data folder's own `config.yaml` if it has one, otherwise the main `config.yaml` beside the app (`validate.config_path`). Everything that reads rules takes the folder: the validator, week detection, HQ decisions, thresholds on the Settings tab and the template.

`setups/minimart.yaml` is the second setup. It changed no Python: only the company name, file prefix (`STR-`), Cover labels, allowed values, thresholds and wording differ, plus a `generator:` block (store-code prefix, staff roles, a 24-item catalogue) used only to make example data. It has no `stock_take` or `incidents` sheet, so the generator writes Tier 1 files and the validator, finding no `recipes.xlsx`, runs Tier 1 only. `generate_data.py --setup minimart` copies the setup into the output folder as `config.yaml`.

What made this work, and what was changed to get there: the file prefix (`OPS-`) and the company name were hard-coded in a few places; they now come from the config. The wastage-spike fault used a café reason ("Overproduction"); it now picks a reason the setup allows, which a first mini-mart run caught as 80 false positives. The deck no longer assumes a stock take or incidents.

Still fixed in code: the column headings inside each sheet (the validator reads rows by heading) and the four sheet types. Making headings configurable means mapping each config heading to the field name the validator uses, the same way `cover_labels` already maps Cover labels to fields.

`tests/test_setups_template.py` checks the mini-mart against its answer key on three seeds (every planted error caught, nothing else), that its outputs build, and that saving thresholds writes to the setup's file, not the main one.

## The blank template

`template.build_template(folder, out)` writes the workbook branches fill in from `load_config(folder)`: the Cover labels (template version pre-filled, the cells to fill shaded), one sheet per table with its headings, dropdowns (data validation) for every allowed-value column and for item codes, number and date checks, every stock item pre-listed on the stock take, an item list and a how-to sheet. Lists live on a hidden `Lists` sheet because a list typed into a validation rule is capped at 255 characters.

The test that matters: a blank template, filled with a real outlet's Cover answers and rows, must give exactly the same exceptions and status as the original file, for both setups. So the template can't drift from the rules.

## Packaging and releases

`packaging/build_app.py build` runs PyInstaller (one file, windowed) and copies `config.yaml`, `setups/`, `examples/`, the user guide and a README beside the `.exe`. When frozen, `validate.HERE` is the `.exe`'s folder, so the rules stay editable. `build_app.py zip` makes `BranchReportConsolidator-<version>-windows.zip`.

`app.py --selftest` validates both examples, builds every output, a template, the follow-up tracker and email drafts (.eml), writes `selftest.txt` and exits non-zero on any failure. The release workflow runs it on the packaged `.exe` before zipping. It earned its place on the first build: python-pptx and python-docx find their templates through paths like `pptx/oxml/../templates`, and inside a one-file app those code folders don't exist, so building the deck failed. The build now ships one small file into each such folder.

To release: on GitHub, **Releases › Draft a new release**, create a tag such as `v1.0.0`, publish. `.github/workflows/release.yml` builds on `windows-latest` (about 6–8 minutes) and attaches the zip. **Actions › release › Run workflow** builds a test zip without a release.

The `.exe` is not code-signed, so Windows SmartScreen warns on first run. A code-signing certificate would remove that; it costs money and isn't needed for a course project.

## Follow-up tracker and email drafts

The validator is stateless: one week at a time. Chasing spans weeks, so `tracker.update(v, out_dir, folder)` keeps a workbook (`follow_up_tracker.xlsx`, sheet *All weeks*) and merges each run into it, keyed by (week, outlet):

- **Deadline** from `submission:` in config (`validate.deadline`: the named day after the Sunday the week ends, at the set time).
- **Received** from the Cover's Submitted on (default) or the file's saved time (`received_time: file`). The Cover is the default because a cloned or zipped repo loses file times, which would make the examples meaningless; a real HQ saving files straight from email should switch to `file`, since the Cover is typed by the branch.
- **Versions** counts different files (size and saved time) seen for the same week: a resend adds one. **First status**, **First flagged** and **Cleared on** keep the history; **Email drafted** is set by the mailer, and the resend window (`resend_within_days`) runs from it.
- **Next step** is recomputed on every run from the current time. Open items are sorted most overdue first.
- On the first run the tracker also reads up to three earlier weeks in the folder, marked *History*: they count towards repeat branches but are never listed as things to chase.
- If the workbook is open in Excel the run still completes; the tab says the tracker wasn't saved.

`mailer.make_drafts` picks a template per branch (missing after the deadline, blocking, provisional or "OK but something to confirm", optionally OK), fills `{placeholders}` from config (unknown ones are left as typed rather than failing), builds the Word notes if needed and writes either Outlook items (`win32com`, `CreateItem(0)`) or `.eml` files with `X-Unsent: 1`, which mail programs open as a new message ready to send. `auto` uses Outlook when it is available and falls back to `.eml` if Outlook fails. Since v1.1 an "ok" email (nothing to fix) is `.Send()`-ed when `mailer.send_check` passes: `auto_send_ok` on, Outlook mode, a valid non-placeholder address, and no "Sent" line for that outlet and week in `email_log.csv`. The app asks HQ to confirm the batch first (`mailer.to_send` lists it). Everything else is `.Save()`-d as a draft. Every email is appended to `email_log.csv` (run ID, user, outcome).

Why drafts and not sending: a wrong address in the outlet master would send one branch's figures to another, and sending needs a stored mail password. A human check of each draft removes both risks. Sending automatically, scheduled reminders before the deadline and a branch upload portal are listed as further work.

`tests/test_followup.py` runs the tracker as a sequence of days: before the deadline (missing is "not due yet"), after it (chase, days overdue), after the drafts (await), after a clean resend (versions 2, cleared) and after the resend window (chase). It also checks the drafts (every placeholder filled, the note attached, `X-Unsent`), the Outlook fallback, and that deadline settings save without losing the file's comments.

Sample data: in full mode the generator writes a Submitted on date and time to each Cover (`generator.late_share` of branches send late) from its own random stream, so no other generated value changes, and adds Manager and Manager email to the outlet master (`.example` addresses, which are never delivered). The timing-test kit is unchanged.

## Unusual patterns (statistics, no AI model)

The team chose this over a GenAI feature (option D of four; the reasons are in the team backbrief): it runs offline, gives the same answer every run, ships inside the .exe and can be tested like the rules.

`anomaly.detect(v, folder)` runs after validation (`gui_logic.run_validation`, wrapped so it can never stop a run) and stores its findings on `v.findings`. It never touches `v.exceptions` or any status.

- **Metrics:** wastage % of sales, sales per labour hour, food cost % and unexplained stock % (the last two only with a stock take), from `outputs.outlet_kpis`.
- **Who takes part:** branches whose file counted and has no open holds (`anomaly.usable`).
- **Lens 1, peers:** modified z = 0.6745 × (x − median) / MAD across branches this week (Iglewicz and Hoaglin). Median and MAD rather than mean and standard deviation, so one extreme branch can't hide another by inflating the spread.
- **Lens 2, own history:** change = x − the branch's own median over its earlier *clean* weeks (no exception at all, at least two); the same modified z across all branches' changes, so a chain-wide shift flags no one. A flagged week is no guide to a branch's usual level: the first version used every week, and the example week raised false alarms from branches whose earlier week had a double-keyed delivery.
- **Spread floor** (`min_spread_pct`, 3% of the typical level): when branches move almost in step the MAD is tiny and trivial differences score as extreme; a first run on the mini-mart raised five such alarms in one week.
- A metric a rule already flagged for that branch (wastage #11, SPLH #15, unexplained stock #23) is not repeated.
- One finding per branch and metric (the stronger lens wins); each carries a question for HQ to ask.

Evidence (10 seeds each, 5 weeks of data):

| Test | Rules | Statistics |
| --- | --- | --- |
| Normal weeks, café (40 branches) | n/a | 0 findings in 10 runs |
| Normal weeks, mini-mart (24 branches) | n/a | 1 finding in 10 runs |
| One branch's staff hours +30% (no shift over 16 h) | 0 of 10 caught | 10 of 10 (own history) |
| One branch's staff hours +20% | 0 of 10 | 6 of 10 |
| One branch's wastage quantities ×1.5 | 0 of 10 | 9 of 10 |
| One branch's wastage quantities ×1.8 | 5 of 10 (rule #11) | the other 5 of 10 |

No other branch was flagged in any of the 20 planted runs. Inflated wastage often shows up as negative unexplained stock: logged wastage that never left the stockroom.

`tests/test_anomaly.py` covers the maths, quiet normal weeks, the inflated-hours case, that the rules' results are identical with it on or off, exclusion of held and blocked figures, no repeats of rule findings, the workbook sheet, and a setup without a stock take.
