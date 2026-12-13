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

The dashboard reads **only** this file (dev or prod) - never the template. The template is a blank
starting copy: `make_example_data.py` copies it to prod only when prod has no file yet, and never
overwrites prod. When the template gains new sheets or columns, bring your existing prod workbook up
to date with

    python scripts\upgrade_workbook.py          (prod; --env dev for dev)

It saves a backup first, adds what is missing (sheets, columns, settings) and keeps all your entries.

| Sheet | Fill in |
|---|---|
| Settings | The plan: start year, horizon, planned spending (today's CHF), returns, planning rates for EUR/GBP pensions (blank = 12-month average), bucket sizes, gold, tax limits |
| Pensions | **Names** your pensions: one line each with currency (CHF/EUR/GBP), yearly amount in today's money, start date (blank = from the start), optional end date, and whether it rises with inflation. Template: Swiss Pension and UK Pension 1 (from the start), UK Pension 2 and Greek Pension (from 1.1.2030) |
| Start | **Start here**: the values at 31 Dec of Plan_Start_Year - Swiss Locked Account (Kind *Locked*, with Locked_Until: counted as shares until then; the tax due on withdrawal is shown), UK Growth Fund and UK Bonds Fund (Kind *Hold*, in GBP: a reserve for the very end - in the total capital and the verdict, but not in the buckets, the yearly buffer or the gold target, never traded), Swiss Pension Capital and Swiss 3rd Pillar Capital (Kind *Pension (taxed)*: the Solothurn capital withdrawal tax is taken off), Swiss Cash. Pension capital after tax + cash = the **Swiss Portfolio**, which the plan splits into cash / bonds / gold / shares. The Pension page shows every step |
| Capital | **From the second year on**: one line per holding at each later 31 December: Pot (pick from the list), bucket = Cash / Bonds / Gold / Growth, and Value_CHF, or Currency + Value for GBP/EUR holdings (converted at the 31 Dec rate). Start-year lines are optional and, if present, used instead of the Start_Values |
| Flows | Per year: income received (all pensions, in CHF); spending (leave blank to use the expense tracker); withdrawn from capital |
| Sales | Every sale: date, pot, purchase date, proceeds, cost - for the 6-month, gains and turnover checks |

Rename pensions and pots in their sheets; the dashboard shows the names you give them. Use the same pot
names in the Capital and Sales sheets (the drop-down lists offer them). Older workbooks without the
Pensions and Start sheets still work: Annual_Income is then the only income and all holdings form one pot.

**Expenses** - `data\<dev|prod>\expenses\expenses_<year>.xlsx` (one file per year; copy the template for a new year)

| Sheet | Fill in |
|---|---|
| Settings | Year, tolerance for "on target" (%), EUR/CHF rate, optional last closed month |
| Months | CH or GR for each month |
| Budget | One line per category with the CHF budget for each month |
| Actuals | What you spent: date, category (from the drop-down), and the amount in CHF, EUR or GBP |

## The command pane

The pane on the left of the dashboard runs the project's scripts, with the output at the bottom
(one at a time; Stop ends a run). Commands marked *dev* / *prod* work on the data area shown at the
top - for prod, unlock it with the password first. Freeze and Rebuild ask for a second click.

- **Start & year end**: Freeze the start, Prepare the next year end (`year_state.py`)
- **Workbook**: Upgrade the pension workbook (`upgrade_workbook.py`)
- **Setup**: Create missing files, Rebuild the dev example (`make_example_data.py`), Set the prod
  password (`set_prod_password.py` - Copy only: it asks for the password, so run it in PowerShell)

Every command also has a Copy button to run it yourself in PowerShell from the project folder.
Close the workbook in Excel before running a command that changes it.

## The start and each year end

1. **Until the pension starts the start is provisional.** The Start sheet's values are taxed and split by
   the plan on every Reload, so changes to the Start sheet or the Settings move the starting point.
   The Pension page marks it *provisional* and shows every step.
2. **When the pension starts, freeze it** (close Excel first):

       python scripts\year_state.py freeze

   It writes the start state as lines for Plan_Start_Year into the Capital sheet and sets
   Start_Frozen_On in Settings. From then on the start no longer changes.
3. **At each year end** (the state at 31 December is the start of the next year):

       python scripts\year_state.py new-year

   It copies the last year end's lines to the next year with the values blank; type in the
   31 December values from your statements (rename or add lines if you bought or sold) and Reload.
   The dashboard always works from the latest year end that has values, and shows a note while a
   prepared year still has empty values.

Both save a backup first and never overwrite anything (prod by default, `--env dev` for dev).

## The Scenarios page

A 5-year projection from the latest year end (or from the start state before the first year end).
Each year follows the plan's rules: January refill (decided on the previous year's shares return),
that year's withdrawal (spending minus pensions) from cash, then the year's returns.
The pensions from 1.1.2030 start on their dates; the Swiss Locked Account opens in its unlock year,
is taxed with the Solothurn tariff and goes into the Swiss shares.

- Sliders: annual spending (CHF a year in today's money, starts at the plan), returns on shares / bonds / gold / cash, inflation, pound and euro vs the franc,
  a delay to the 2030 pensions, a market shock in year 1 or 2, and whether the locked account opens.
- Presets: Base, Bad start, Two bad years, Low returns, Spend +15%, Pensions 1 year late.
- Shaded years = the focus years (before the pensions start and the locked account opens).
- Dashed line = the base case, to compare. Warnings: cash ran short, shares sold after a fall,
  below the safety floor, capital ran out.
- Year 1 of the base case gives the same trades as the action plan on the pension page.
- Nothing is saved: the sliders only change what is shown. The returns are assumptions, not forecasts.


EUR and GBP amounts are converted to CHF at the rate of the expense's own date (or the last trading
day before it), from the markets project's daily rates file:

    C:\Users\marin\PyCharmMiscProject\index_analysis\data\fx_closes.csv

That file is updated by the **Currencies** step (daily step 8) in the markets dashboard. Its location is
the setting `fx_file` in `config\settings.json` - edit that line if the file moves (an example is in
`templates\settings_example.json`). If the file is missing, the fallback rates `EUR_CHF` / `GBP_CHF` in
the workbook's Settings sheet are used and the dashboard says so. An amount entered in CHF is always
used as it is.

## How the verdicts are worked out

- **Pension**: the planned withdrawal each year = planned spending (rising with inflation) minus the
  pensions paid that year (each from its start date; inflation-linked ones rise too). So withdrawals
  drop when UK Pension 2 and the Greek pension start.
  *Required capital* at a year end = what pays those withdrawals until the end of the horizon at the
  expected return. Capital above it = **on track (surplus)**; below = **not on track (deficit)**.
  *Sustainable next year* = the withdrawal (rising with inflation) the current capital supports to the end.
- **Withdrawal tax** (start): the pension capital (2nd + 3rd pillar, all together, as the tax office adds
  them up) is taxed with the Solothurn tariff for capital payouts incl. the federal tax (Settings
  Capital_Tax_Tariff = Married or Single). This is an estimate: for the exact figure use the tax office's
  calculator and enter the % in Capital_Tax_pct.
- **Pots and buckets**: the bucket targets use the plan's capital: the Swiss Portfolio and the locked
  account. The UK funds (Hold) are a reserve for the very end: in the total capital, not in the buckets. Cash target = the next Cash_Years of planned withdrawals, bonds = the
  Bond_Years after. The refill only sells from *Managed* pots that are not locked in January; a locked
  pot joins in the first January after its Locked_Until date.
- **Action plan** (Pension page): for January of the next year, the targets per bucket (all pots and
  the part the managed pots must hold), the trades per holding in order (sell / buy, amount, why,
  estimated realized gain from the cost basis) and each managed holding before and after. Sales and
  buys are spread over the holdings of a bucket by their value; amounts are rounded to CHF 100.
  The template sets Cash_Years 2 + Bond_Years 5 = cash and bonds worth 7 years of withdrawals.
- **Refill rule**: cash first. After a good year for shares, sell shares; after a bad year, sell bonds and
  leave shares to recover. Refill the bond reserve fully only once shares are back above their starting
  value, otherwise half the gap. Cash + bonds should stay above the safety floor.
- **Gold bucket** (Settings `Gold_pct`, default 5% of the capital; 0 = no gold; Bucket = Gold in the
  Capital and Sales sheets): gold is sold first for the cash and bond refills when it is above its
  band (target ± `Gold_Band_pct`, default 20% of the target), e.g. after a bad year for shares. After a
  good year for shares it is topped up from shares if below the band, or the excess goes into shares.
  Inside the band nothing is done. Gold is not counted in the safety floor (it can fall too).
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
