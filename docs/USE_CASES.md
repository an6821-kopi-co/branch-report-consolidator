# Who else can use this

The Branch Report Consolidator was built for Kopi & Co, a fictional 40-outlet café chain. The problem it solves is common: a head office collects the same spreadsheet from many sites every week, checks it by hand, chases the late ones and sends feedback.

Every business rule lives in `config.yaml`, not in the code. The second ready-made setup, `setups/minimart.yaml`, runs a 24-store mini-mart chain with the same app.

## Ready with a settings change

These organisations collect a weekly branch return with the same shape: wastage or write-offs and staff hours, optionally with a stock take and an incident log.

| Organisation | Their weekly branch report | What to change in config.yaml |
| --- | --- | --- |
| Restaurant and café chains | Food wastage, kitchen and service hours, stock count | Company name, item categories, waste reasons, roles, wastage threshold |
| Bakery chains | Unsold and damaged bakes, production and counter hours | Categories, reasons, thresholds |
| Mini-marts and convenience stores | Write-offs (expired, damaged, theft), store hours | Already set up: see `setups/minimart.yaml` |
| Food court and canteen operators | Stall wastage, staff hours, hygiene incidents | Categories, roles, incident types |
| Pharmacy and beauty retail chains | Expired and damaged stock, staff hours | Categories, reasons, thresholds |

## Same workflow, different report

Organisations whose returns have a different shape can reuse the workflow: the submission deadline, the late and missing tracker, the chasing emails, the cell-level feedback notes and the consolidated workbook. Checking their own report needs new rules written in the code.

- Clinic and dental groups: weekly patient volumes, consumables used, staff hours
- Regional sales offices: weekly pipeline and sales returns
- Facilities and property managers: site inspection checklists
- Franchise networks: weekly sales and royalty returns
- School and campus clusters: attendance and facilities returns

## What you can change in config.yaml

- Company name and how branch files are named (for example `OPS-KC01-20261122.xlsx`)
- Sheet names of the branch template (column headings stay fixed, because the checks read each column by name)
- Allowed values: categories, reasons, roles, absence codes, incident types
- Thresholds: wastage as % of sales, maximum daily hours, productivity outliers, food cost band
- How sensitive the unusual-pattern check is
- The submission deadline (day and time) and the wording of the chasing emails

Thinking of using it at your organisation? Open a **Feature request** under **Issues** and tell us about your report.
