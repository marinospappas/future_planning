# Pension planning and expense tracking

Two dashboards under one overview, running on your own computer:

1. **Pension & investments** - each year end: is the capital on track to last the planned years?
   One outcome per year: **on track (surplus)** or **not on track (deficit)**, with the withdrawal
   that would keep you on plan, the bucket refill to do in January, and the private-investor tax checks.
2. **Expenses** - each month: actual spending against budget per category, **on target / over / under**,
   Switzerland vs Greece months, and the year forecast. The year's spending feeds the pension check.

## Folders

| Folder | What is in it |
|---|---|
| `scripts\` | All the code. No data. |
| `scripts\common\` | Shared helpers: paths, spreadsheet reading, prod password |
| `scripts\pension\` | Pension model |
| `scripts\expenses\` | Expense model |
| `scripts\web\` | The dashboard page |
| `config\` | `settings.json` (where the exchange rates are) |
| `auth\` | `prod_auth.json` (the prod password, stored only as a hash) |
| `templates\` | Empty workbooks to start a new year or area |
| `data\dev\pension\`, `data\dev\expenses\` | EXAMPLE numbers for development and testing |
| `data\prod\pension\`, `data\prod\expenses\` | YOUR real numbers (password protected in the dashboard) |
| `docs\` | This file |

## First start

```
cd "Y:\Shared Documents\Marinos\My Docs\Financial\Pension_Planning_and_Tracking"
pip install pandas openpyxl
python scripts\make_example_data.py          (creates templates, dev examples, empty prod files)
python scripts\set_prod_password.py          (choose the prod password)
python scripts\finance_dashboard.py          (opens http://localhost:8060)
```

Or double-click `start_dashboard.bat`.

## Daily use

- Edit the spreadsheets in Excel, **save and close**, then press **Reload** in the dashboard.
- Switch **Dev (example) / Prod** in the top bar. Prod asks for the password; switching back to Dev
  locks prod again. A prod session also ends when the dashboard stops.
- The dashboard only reads the files. It never changes them.

## The spreadsheets

**Pension** - `data\<dev|prod>\pension\pension_plan.xlsx`

| Sheet | Fill in |
|---|---|
| Settings | The plan: start year, horizon, income, planned spending (today's CHF), returns, bucket sizes, tax limits |
| Capital | One line per holding at **each 31 December** (value and cost), bucket = Cash / Bonds / Growth |
| Flows | Per year: income received; spending (leave blank to use the expense tracker); withdrawn from capital |
| Sales | Every sale: date, purchase date, proceeds, cost - for the 6-month, gains and turnover checks |

**Expenses** - `data\<dev|prod>\expenses\expenses_<year>.xlsx` (one file per year; copy the template for a new year)

| Sheet | Fill in |
|---|---|
| Settings | Year, tolerance for "on target" (%), EUR/CHF rate, optional last closed month |
| Months | CH or GR for each month |
| Budget | One line per category with the CHF budget for each month |
| Actuals | What you spent: date, category (from the drop-down), and the amount in CHF, EUR or GBP |

## Exchange rates

EUR and GBP amounts are converted to CHF at the rate of the expense's own date (or the last trading
day before it), from the markets project's daily rates file:

    C:\Users\marin\PyCharmMiscProject\index_analysis\data\fx_closes.csv

That file is updated by the **Currencies** step (daily step 8) in the markets dashboard. Its location is
the setting `fx_file` in `config\settings.json` - edit that line if the file moves (an example is in
`templates\settings_example.json`). If the file is missing, the fallback rates `EUR_CHF` / `GBP_CHF` in
the workbook's Settings sheet are used and the dashboard says so. An amount entered in CHF is always
used as it is.

## How the verdicts are worked out

- **Pension**: the planned withdrawal each year is (planned spending - income), rising with inflation.
  *Required capital* at a year end = what pays those withdrawals until the end of the horizon at the
  expected return. Capital above it = **on track (surplus)**; below = **not on track (deficit)**.
  *Sustainable next year* = the withdrawal (rising with inflation) the current capital supports to the end.
- **Refill rule**: cash first. After a good year for shares, sell shares; after a bad year, sell bonds and
  leave shares to recover. Refill the bond reserve fully only once shares are back above their starting
  value, otherwise half the gap. Cash + bonds should stay above the safety floor.
- **Expenses**: a month or category is **on target** within +/- the tolerance (default 5%), otherwise
  **over** or **under**. Months count once they are closed (up to the latest expense entered, or the
  month set in Settings). Year forecast = actual so far + budget for the open months.

## Notes

- The prod password protects the dashboard view only; it does not encrypt the files. Keep the project
  folder on a drive and account only you can open (Windows permissions, BitLocker), and keep a backup.
- The dashboard listens only on this computer (127.0.0.1); nothing is sent anywhere.
- The markets dashboard uses port 8050; this one uses 8060, so both can run together.
- These are planning tools with your own assumptions, not financial or tax advice.

## The overview page

Besides the two verdicts, the overview shows:

- **Things to act on**: the refill steps for the year (planned), private-investor checks that failed or
  are close (act / watch: short holdings, gains above 75% of the limit, turnover) and the three expense
  categories furthest over budget this year.
- **This month**: the month you are in (current year's file only), spent so far against its budget and
  where it ends at the current pace, with the biggest categories.
- **Data up to date?**: last expense entry (flagged after 3 weeks), latest year-end capital snapshot
  (flagged once a year end is missing after January) and the exchange rates (flagged after 4 days).
- **Exchange rates**: CHF/EUR and GBP/CHF from the markets project, with 1 week / 1 month / 1 year changes.
