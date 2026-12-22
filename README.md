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
2. Enter the passcode and token. Tick **Remember** only on your own computer.
3. Add the Excel files. You can add only the job card dump; targets and PSF stay as last published.
4. Click **Publish to dashboard**.

At the start of a month, also add that month's inflow report (new targets) and PSF report.

## Sharing with executives

Send the link and the passcode separately. A link can open one executive directly: `https://tvslanka-dms.github.io/TVS-Service-Intelligence/#Buddika`.
Everyone with the passcode can see all executives. To change the passcode, add all three reports in `admin.html` with the new one.

## How numbers are counted

- **Duplicates:** rows with the same Dealer ID, Branch ID, Job Card ID, Frame Number and Kilometers count once.
- **Executive and target:** from the sheet INFLOW DEALER WISE (`NEW SE`, `DMS CODE`, `... TOTAL TARGET`).
- **PSF:** from the sheet PSF Dealer Wise.
- **Paid / Free / Other:** from Service Type. The inflow report's "Paid actual" is Paid + Free here.
- **Not closed:** every status except Closed and Cancelled.
- **Not assigned:** dealers with no executive in the inflow report. They are left out of Target achieved.

## Privacy

A public repository can be seen by anyone, so **never upload the Excel files to GitHub**. `admin.html` reads them on your computer and publishes only dealer totals, encrypted with the passcode.
