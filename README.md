# TVS Lanka Service Dashboard

Job cards, targets and PSF for each executive and their dealers.

- `index.html`: executives open this. It checks for new data every 2 minutes.
- `admin.html`: you upload the Excel reports here.

## Setup (one time)

1. **Website.** Go to **Settings > Pages**. Under Branch choose `main` and `/ (root)`, then **Save**. After 1-2 minutes the site is at https://tvslanka-dms.github.io/TVS-Service-Intelligence/.
2. **Token.** Go to your profile picture > **Settings > Developer settings > Personal access tokens > Fine-grained tokens > Generate new token**.
   - Resource owner: `TVSLanka-DMS`
   - Repository access: **Only select repositories**, then `TVS-Service-Intelligence`
   - Permissions > Repository permissions > **Contents: Read and write**
   - Copy the token. When it expires, make a new one the same way.

## Every day

1. Open `https://tvslanka-dms.github.io/TVS-Service-Intelligence/admin.html`.
2. Enter the manager passcode and token. Tick **Remember** only on your own computer.
3. Add the Excel files. You can add only the job card dump; targets and PSF stay as last published.
4. Click **Publish to dashboard**.

At the start of a month, also add that month's inflow report (new targets) and PSF report.

## Passcodes

Everyone uses the same link: https://tvslanka-dms.github.io/TVS-Service-Intelligence/. The passcode decides what opens.

- **Executive passcode:** only that executive's dealers.
- **Manager passcode:** all executives. `admin.html` needs this one, so keep it to yourself and managers.

The first time, paste the executive passcodes into `admin.html`, one per line, as `Name = passcode`. They are kept, locked with the manager passcode, so later uploads need only the manager passcode. To change one, click **Show published passcodes**, edit the line, add a report and publish.

Never write passcodes in this repository. An old passcode still opens old versions of `data.json` in the repository history.

## How numbers are counted

- **Duplicates:** rows with the same Dealer ID, Branch ID, Job Card ID, Frame Number and Kilometers count once.
- **Executive and target:** from the sheet INFLOW DEALER WISE (`NEW SE`, `DMS CODE`, `... TOTAL TARGET`).
- **Executive names:** `RENAME` in `assets/core.js` changes a name from the reports for display. Passcodes use the displayed name.
- **C14 (dealer 70157):** not in INFLOW DEALER WISE, so its executive is set in `assets/core.js` (`OUTLETS`) and its target comes from the `C 14` row of INFLOW ACHIEVEMENT.
- **PSF:** from the sheet PSF Dealer Wise.
- **Paid / Free / Other:** from Service Type. The inflow report's "Paid actual" is Paid + Free here.
- **Not closed:** every status except Closed and Cancelled.
- **Not assigned:** dealers with no executive in the inflow report. They are left out of Target achieved.

## Privacy

A public repository can be seen by anyone, so **never upload the Excel files to GitHub**. `admin.html` reads them on your computer and publishes only dealer totals, encrypted with the passcodes.
