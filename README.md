# Monthly Budget

A dashboard for the Monthly Budget Google Sheet. It shows each month and year against budget, lets you investigate overruns and flag why they happened, and finds patterns in spending.

## How it fits together

- **The page** (`index.html`) lives here and is hosted on GitHub Pages. It holds no financial data.
- **The API** (`apps-script/Code.gs`) lives inside the Google Sheet. The page asks it for the data and sends it any flags you save.
- **The secret key** is what stops anyone else reading the data. It is stored once on each device. Treat it like a password.

The script only changes your own tabs when you press a button that says so:

- **Budgets**: Reallocate, Move to Cash, Publish, and Adjust on the bills screen. Rows are matched exactly on month, line, section and person.
- **Transactions**: Reconcile, and Fix a transaction (tap any single transaction).
- **Map**: only when you change a category for every payment like it.

It reads each change back before saying it worked, and records it in the Change Log. Fixes can be undone from Settings. Everything else goes to tabs it creates:

| Tab | What it holds |
|---|---|
| Merchant | Every bank description and the merchant name it rolls up to. Fix a wrong name in column B and set column C to `manual`. |
| Flags | Every merchant you flag in investigate mode, with the reason and note. |
| Markers | Optional timeline labels: a date in column A, a short label in column B. |
| Plan Draft | Saved drafts of next year's budget, one row per person, month and line. |
| Change Log | Every reallocation and publish the app makes, with before and after values. |
| Merchant Fixes | Names corrected for one payment only. |
| Subscriptions | Your keep, renegotiate or cancel decisions, with reminder dates. |
| Bills | Bills you added, and predicted ones you told the app to stop expecting. |
| Scenarios | Saved what-if scenarios for next year. |
| App Settings | Who gets the emails, how long before an import reminder, and what counts as everyday spending. |
| Budgets backup … | A copy of Budgets taken before each publish. The last five are kept. |

## Setting up the Apps Script

1. Open the **Monthly Budget** sheet, then **Extensions > Apps Script**.
2. Delete what is in `Code.gs`, paste in the contents of `apps-script/Code.gs`, and save.
3. Choose `setup` in the function list at the top and press **Run**. Approve the permissions when asked.
4. Open **Execution log**. Copy the secret key, and check that the row counts look right.
5. **Deploy > New deployment**. Type: **Web app**. Execute as: **Me**. Who has access: **Anyone**. Press **Deploy** and copy the web app URL (it ends in `/exec`).

After changing `Code.gs` later: **Deploy > Manage deployments > Edit > Version: New version > Deploy**. The URL stays the same.

## Phone and laptop

It is one page with two layouts. Up to 700px wide it uses the phone layout: slimmer header, sections collapsed, and next year's budget one month at a time. Numbers and buttons come from the same functions, so a change to a figure shows on both.

## Turning on emails

1. In the Apps Script editor, choose `turnOnEmails` in the function list and press **Run**. Approve the permissions. A test email goes to you only.
2. Deploy a new version, as above.

It checks once each morning around 7 am and sends: a halfway summary, a one-week-to-go summary, and an import reminder if nothing has been imported for more than 10 days. The closing email goes when you reconcile the month. Addresses live in the App Settings tab, never in this code. Run `turnOffEmails` to stop.

## Connecting a device

Open the GitHub Pages link, paste the web app URL and the secret key, then **Connect**. To add a second device, open **Settings > Copy setup link for another device** and send the link to yourself privately.

On iPhone: open the link in Safari, then **Share > Add to Home Screen**.
