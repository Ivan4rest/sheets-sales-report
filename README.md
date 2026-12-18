# Google Sheets sales report (Apps Script)

Demo project: a Google Sheets add-on script that turns a raw **Orders** tab into a weekly **Report** tab with a chart, lists bad rows on a **Problems** tab, emails the summary and can run by itself every morning.

![email](docs/email-preview.png)

## What it does

- **Report tab**: revenue, paid orders, average order, refunds and cancellations for the period, each compared with the period before (green / red change); revenue by day with a column chart; top 5 products; managers with their share of revenue.
- **Problems tab**: rows that would quietly skew the numbers are left out and listed with the reason: duplicate order ID, a date it cannot read, text instead of a quantity, an unknown status. The email says how many rows were left out.
- **Understands messy input**: dates as `2026-12-01`, `01.12.2026` or real date cells; prices like `$39.50` or `39,5`; an empty status counts as paid.
- **Email**: an HTML summary (the picture above is the real output for `sample/orders.csv`), with the revenue and its change in the subject line.
- **Daily run**: menu *Reports → Turn on daily report* installs one time-driven trigger at the hour from the Settings tab; turning it on again replaces it, never doubles it.
- **Settings tab** (created on first run): who gets the email, period length, optional fixed end date, send hour.

## Install in a Google Sheet

1. Create a sheet with an **Orders** tab and these columns: `Date, Order ID, Customer, Product, Quantity, Unit price, Manager, Status` (or import `sample/orders.csv`).
2. *Extensions → Apps Script*, add the files from `src/` (`Code.gs`, `report.gs`, and `appsscript.json` via *Project settings → Show manifest*). Or with [clasp](https://github.com/google/clasp): copy `.clasp.json.example` to `.clasp.json`, put in the script ID, `clasp push`.
3. Reload the sheet: a **Reports** menu appears. *Build report now* builds the tabs; fill in *Report email* on the Settings tab and use *Build and email report*.

The script asks only for the scopes it uses: this spreadsheet, sending email as you, its own trigger and the menu.

## Tests

The report logic (`src/report.gs`) has no Google calls, so it runs in Node as is. `test/fake-google.js` is a small in-memory stand-in for `SpreadsheetApp`, `MailApp`, `ScriptApp` and `Charts`, which lets `Code.gs` run unchanged end to end: tabs written, formats applied, chart placed clear of the tables, email sent, trigger installed once.

```
npm test

✔ broken rows are reported, not counted
✔ dates in several formats and money with symbols are understood
✔ missing columns give a clear error
✔ totals match an independent recount of the sample
✔ change is "new" when the previous period had nothing
✔ end to end in a fake spreadsheet: Report, Problems, Settings, email, trigger
✔ first run creates the Settings tab and refuses to email without an address
```

`npm run preview` runs the script on the sample and writes the email to `docs/email-preview.html`. Tests run in GitHub Actions on every push.

## Files

| Path | What |
|---|---|
| `src/Code.gs` | menu, reading and writing tabs, chart, email, trigger |
| `src/report.gs` | parsing, checks, totals and the email HTML (pure functions) |
| `src/appsscript.json` | manifest with the minimal scopes |
| `sample/orders.csv` | six weeks of generated orders with four broken rows (`npm run sample`) |
| `test/` | Node tests and the fake Google services |
