# Publishing checklist (GitHub)

For the team. Do these in order, once the code is pushed. Each step says where to click.

## 1. Push the code (GitHub Desktop)

1. Unzip the release ZIP over your local clone (`Documents\GitHub\branch-report-consolidator`), replacing files.
2. GitHub Desktop shows the changes. Summary: `v1.0: Windows app, mini-mart setup, blank template`. **Commit to main**, then **Push origin**.
3. On github.com, open the **Actions** tab: the `tests` run should go green on Ubuntu and Windows (about 5 minutes).

## 2. Make the repo easy to find

On the repo's front page, click the gear next to **About** (right-hand side):

- **Description:** `Checks every branch's weekly Excel report against your rules, consolidates what can be trusted, writes each branch a fix-it note and builds the meeting deck. Windows app, no Python needed.`
- **Website:** `https://github.com/an6821-kopi-co/branch-report-consolidator/releases/latest`
- **Topics:** `excel-automation` `office-automation` `report-automation` `python` `openpyxl` `python-docx` `python-pptx` `tkinter` `data-validation` `business-analytics` `pyinstaller`
- Untick **Packages** and **Deployments** if shown, so the sidebar stays short.

**Settings › General › Social preview › Edit › Upload an image:** `docs/img/social_preview.png`. This is the picture LinkedIn shows when the repo link is posted.

## 3. Publish v1.0.0

1. **Releases** (right-hand side) › **Draft a new release**.
2. **Choose a tag** › type `v1.0.0` › **Create new tag on publish**. Target: `main`.
3. **Release title:** `v1.0.0`. **Description:** paste [`RELEASE_NOTES.md`](RELEASE_NOTES.md).
4. Tick **Set as the latest release**. **Publish release**.
5. Open **Actions**: the `release` run builds the Windows app, self-tests it and attaches `BranchReportConsolidator-v1.0.0-windows.zip` to the release (6–8 minutes). If it fails, the self-test output in the log says why.
6. On a Windows PC: download the zip from the release page, unzip, double-click the `.exe`, press **Validate**. That is the test a stranger will do.

Every download of that zip is counted. The count shows on the README's downloads badge and in the API (`/repos/an6821-kopi-co/branch-report-consolidator/releases`). Clones and **Download ZIP** of the source aren't counted publicly; the owner sees them for 14 days under **Insights › Traffic**.

To fix something after publishing: push the fix, then publish `v1.0.1` the same way. Don't delete a release: its download count goes with it.

## 4. Everyone commits from their own account

Each teammate, signed in to GitHub Desktop with their own account (**File › Options › Accounts**), clones the repo and makes at least one real commit, for example adding their name under **Contributors** in the README. Check **Insights › Contributors** shows everyone.

## 5. Tell people

Post on LinkedIn with the release link (not the repo link: the release page has the download button), the demo GIF (`docs/img/demo.gif`) or a short screen recording, and the course name. Ask teammates to repost from their own accounts.
