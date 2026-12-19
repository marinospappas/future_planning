#!/usr/bin/env python3
"""
Creates the spreadsheets:

    templates/pension_plan_template.xlsx      empty pension workbook (headers, settings, instructions)
    templates/expenses_template.xlsx          empty expense workbook
    data/dev/pension/pension_plan.xlsx        EXAMPLE numbers (not yours) for building and testing
    data/dev/expenses/expenses_<year>.xlsx    EXAMPLE budget and 10 months of example spending
    data/prod/...                             empty copies to fill with your real numbers (only if missing)

    python scripts\\make_example_data.py              create what is missing (never overwrites prod)
    python scripts\\make_example_data.py --dev-reset  also rebuild the dev examples from scratch

Needs openpyxl:  pip install openpyxl
"""
import argparse
import datetime as dt
import random
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Alignment, Font, PatternFill  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

from common.paths import TEMPLATES, data_dir, pension_file  # noqa: E402

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
HEAD = Font(bold=True, color="FFFFFF")
FILL = PatternFill("solid", fgColor="1F3A68")
NOTE = Font(italic=True, color="666666")
CHF = '#,##0'
EXAMPLE_YEAR = 2027


def sheet(wb, name, headers, rows=(), widths=None, formats=None, first=False):
    ws = wb.active if first else wb.create_sheet(name)
    ws.title = name
    ws.append(headers)
    for c in ws[1]:
        c.font, c.fill, c.alignment = HEAD, FILL, Alignment(vertical="center")
    for r in rows:
        ws.append(list(r))
    for i, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(h, max(12, len(h) + 3))
        if formats and h in formats:
            for row in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                for c in row:
                    c.number_format = formats[h]
    ws.freeze_panes = "A2"
    return ws


def instructions(wb, lines):
    ws = wb.create_sheet("Instructions")
    ws.column_dimensions["A"].width = 110
    for i, t in enumerate(lines, 1):
        ws.cell(row=i, column=1, value=t).alignment = Alignment(wrap_text=True)
    ws["A1"].font = Font(bold=True, size=13)


# ------------------------------------------------------------------ pension workbook
PENSION_SETTINGS = [
    ("Plan_Start_Date", None, "The day the plan starts (e.g. 01.01.2027): its first year of withdrawals; the start values are those of 31 Dec the year before"),
    ("Plan_End_Date", None, "The date the money must last until (e.g. 31.12.2056): the plan runs to the end of that year"),
    ("Annual_Spending_Plan", None, "Planned spending per year incl. taxes, today's CHF (from the expense budget)"),
    ("Annual_Income", 0, "Other regular income per year in today's CHF, on top of the Pensions sheet (usually 0)"),
    ("Real_Return_pct", 4, "Expected return of the GROWTH holdings after inflation and fund costs, % a year (only Growth earns it)"),
    ("Safe_Return_pct", 0, "Return of cash, bonds and gold, % a year before inflation (0 = they earn nothing)"),
    ("Inflation_pct", 1, "Expected inflation, % a year"),
    ("Plan_EUR_CHF", None, "CHF per euro for the pensions in the plan; blank = 12-month average from the rates file"),
    ("Plan_GBP_CHF", None, "CHF per pound for the pensions in the plan; blank = 12-month average from the rates file"),
    ("Capital_Tax_Tariff", "Married", "Withdrawal tax on the pension capital: Married or Single (Solothurn tariff incl. federal tax)"),
    ("Capital_Tax_pct", None, "Optional: your exact withdrawal tax in % of the pension capital (from the tax office's calculator)"),
    ("Cash_Years", 2, "Cash bucket: years of planned withdrawals"),
    ("Bond_Years", 5, "Bond bucket: years of planned withdrawals after the cash years (cash + bonds = 7 years)"),
    ("Safety_Floor_Years", 3, "Cash + bonds should not fall below this many years of withdrawals"),
    ("Gold_pct", 5, "Gold bucket: target share of the capital in % (0 = no gold)"),
    ("Gold_Band_pct", 20, "Gold is rebalanced only when it drifts more than this % from its target"),
    ("Net_Taxable_Income", None, "Net taxable income from the tax return (for the gains check)"),
    ("Gains_Limit_pct", 50, "Realized gains should stay below this % of net income"),
    ("Min_Holding_Months", 6, "Hold every position at least this long before selling"),
    ("Turnover_Multiple", 5, "Buys + sells per year at most this multiple of the capital"),
]
# the names used everywhere (Capital and Sales sheets, the dashboard); rename them here as you like
PENSIONS = [  # name, currency, start, inflation-linked, note
    ("Swiss Pension", "CHF", None, "Yes", "Paid from the start of the plan"),
    ("UK Pension 1", "GBP", None, "Yes", "Paid from the start of the plan"),
    ("UK Pension 2", "GBP", dt.date(2030, 1, 1), "Yes", "Starts 1 Jan 2030"),
    ("Greek Pension", "EUR", dt.date(2030, 1, 1), "No", "Starts 1 Jan 2030"),
]
# the start of the plan: five lines (rename them as you like; add lines if needed)
START = [  # item, kind, currency, bucket, locked until, note
    ("UK Growth Fund", "Hold", "GBP", "Growth", None, "Reserve for the very end: in the total capital, not in the buckets or the yearly buffer, never traded"),
    ("UK Bonds Fund", "Hold", "GBP", "Bonds", None, "Reserve for the very end: in the total capital, not in the buckets or the yearly buffer, never traded"),
    ("Swiss Pension Capital", "Pension (taxed)", "CHF", "", None, "2nd pillar / vested benefits: withdrawal tax, then managed by the plan"),
    ("Swiss 3rd Pillar Capital", "Pension (taxed)", "CHF", "", None, "Pillar 3a: withdrawal tax (added to the 2nd pillar for the rate), then managed"),
    ("Swiss Cash", "Cash", "CHF", "", None, "No tax: goes straight into the managed capital"),
    ("Swiss Locked Account", "Locked", "CHF", "Growth", dt.date(2031, 6, 1),
     "Tied up until Locked_Until: counted as shares until then, then taxed on withdrawal and managed"),
]
START_HEAD = ["Item", "Kind", "Currency", "Value", "Bucket", "Locked_Until", "Note"]
EXAMPLE_START = {"UK Growth Fund": 140000, "UK Bonds Fund": 70000, "Swiss Pension Capital": 600000,
                 "Swiss 3rd Pillar Capital": 150000, "Swiss Cash": 120000, "Swiss Locked Account": 180000}
MANAGED_POT = "Swiss Portfolio"
POT_NAMES = [x[0] for x in START if x[1] in ("Hold", "Locked")] + [MANAGED_POT]


def start_rows(example):
    return [[n, k, c, EXAMPLE_START.get(n) if example else None, b, lk, note] for n, k, c, b, lk, note in START]


PENSION_INSTR = [
    "Pension and investment plan - how to fill this workbook",
    "Settings: the plan. Amounts in today's francs; the dashboard adds inflation for later years.",
    "Pensions: one line per pension with its NAME, currency (CHF, EUR or GBP), yearly amount in today's money of "
    "that currency, and the date it starts (blank = from the start of the plan). End_Date is optional. "
    "Inflation_Linked = Yes if the pension rises with inflation, No if it stays the same. Person = who receives the "
    "pension: your initials (e.g. M or E) or 1 and 2, at most two people (each spouse is taxed separately in the UK and "
    "in Greece, so this matters for the tax estimate). "
    "The names appear on the dashboard.",
    "Start (START HERE): the value of each item at 31 Dec of Plan_Start_Year, in its Currency. Kind = Hold: not "
    "managed by the plan (the UK funds): a reserve for the very end - counted in the total capital and the verdict, but not in the buckets, the yearly cash/bond buffer or the gold target, and never traded. Kind = "
    "Pension (taxed): Swiss pension capital (2nd pillar) and 3rd pillar - all of them are added together and the "
    "Solothurn capital withdrawal tax is taken off (Settings: Capital_Tax_Tariff, or your exact % in Capital_Tax_pct). "
    "Kind = Locked: an account tied up until Locked_Until (the Swiss locked account) - counted in the capital as "
    "shares until then; the dashboard shows the tax due when it is withdrawn. "
    "Kind = Cash: Swiss cash, no tax. Pension capital after tax + cash = the Swiss Portfolio, which the plan splits into "
    "cash, bonds, gold and shares by the Settings. The Pension page shows every step of this calculation.",
    "Capital (from the second year on): one line per holding at each later YEAR END (31 Dec), from your statements. "
    "Pot = UK Growth Fund, UK Bonds Fund (the Hold items of the Start sheet) or Swiss Portfolio - pick it from the list. "
    "Bucket = Cash, Bonds, Gold or Growth. Give Value_CHF, or Currency (EUR/GBP) + Value: those are converted at the "
    "31 Dec rate. Cost_Basis_CHF = what you paid (for the gains check). Lines for the start year are optional: if you "
    "enter them, they are used instead of the Start sheet.",
    "Flows: per year the income received (all pensions, in CHF) and the spending. Leave Spending_Actual blank to take it "
    "from that year's expense tracker. Leave Withdrawn_From_Capital blank to use spending minus income.",
    "Sales: every sale of an investment, with pot, purchase date and cost, so the dashboard can check the "
    "6-month holding period, the gains limit and the turnover limit.",
    "The dashboard reads this file every time you press Reload: save it (and close Excel) after editing.",
]


def _dropdown(ws, formula, cells, title, text):
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    dv.error, dv.errorTitle = text, title
    ws.add_data_validation(dv)
    dv.add(cells)


def pension_workbook(path, example):
    wb = Workbook()
    st = [list(r) for r in PENSION_SETTINGS]
    if example:
        vals = {"Plan_Start_Date": dt.date(2027, 1, 1), "Plan_End_Date": dt.date(2056, 12, 31), "Annual_Spending_Plan": 84000, "Net_Taxable_Income": 45000}
        for r in st:
            if r[0] in vals:
                r[1] = vals[r[0]]
    ws = sheet(wb, "Settings", ["Setting", "Value", "Note"], st, {"Setting": 24, "Value": 14, "Note": 90}, first=True)
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=3):
        row[0].font = NOTE
    for row in ws.iter_rows(min_row=2, max_col=2):
        if row[0].value in ("Plan_End_Date", "Plan_Start_Date"):
            row[1].number_format = "dd.mm.yyyy"

    amounts = {"Swiss Pension": 18000, "UK Pension 1": 14000, "UK Pension 2": 9000, "Greek Pension": 8400} if example else {}
    ws = sheet(wb, "Pensions", ["Pension", "Currency", "Annual_Amount", "Start_Date", "End_Date", "Inflation_Linked", "Note", "Person"],
               [[n, c, amounts.get(n), d, None, l, note, 1] for n, c, d, l, note in PENSIONS],
               {"Pension": 24, "Annual_Amount": 15, "Note": 40, "Person": 9}, {"Annual_Amount": CHF})
    for row in ws.iter_rows(min_row=2):
        row[3].number_format = row[4].number_format = "dd.mm.yyyy"
    _dropdown(ws, '"CHF,EUR,GBP"', "B2:B50", "Currency", "CHF, EUR or GBP")
    _dropdown(ws, '"Yes,No"', "F2:F50", "Inflation linked", "Yes or No")

    ws = sheet(wb, "Start", START_HEAD, start_rows(example), {"Item": 26, "Kind": 16, "Value": 14, "Locked_Until": 13, "Note": 80},
               {"Value": CHF})
    for row in ws.iter_rows(min_row=2):
        row[5].number_format = "dd.mm.yyyy"
    _dropdown(ws, '"Hold,Pension (taxed),Locked,Cash"', "B2:B50", "Kind", "Hold, Pension (taxed), Locked or Cash")
    _dropdown(ws, '"CHF,EUR,GBP"', "C2:C50", "Currency", "CHF, EUR or GBP")
    _dropdown(ws, '"Growth,Bonds,Gold,Cash"', "E2:E50", "Bucket", "Growth, Bonds, Gold or Cash (Hold items)")

    cap_rows, flow_rows, sale_rows = [], [], []
    if example:
        flow_rows = [[2027, 33300, None, None, "Swiss Pension + UK Pension 1; spending from the expense tracker"],
                     [2028, 33700, 86000, None, "Example: spending above plan"]]
    ws = sheet(wb, "Capital", ["Year", "Pot", "Account", "Holding", "ISIN", "Bucket", "Value_CHF", "Currency", "Value",
                               "Cost_Basis_CHF"], cap_rows,
               {"Pot": 24, "Holding": 36, "ISIN": 16}, {"Value_CHF": CHF, "Value": CHF, "Cost_Basis_CHF": CHF})
    _dropdown(ws, '"' + ",".join(POT_NAMES) + '"', "B2:B5000", "Unknown pot", "Pick a pot: " + ", ".join(POT_NAMES))
    _dropdown(ws, '"Cash,Bonds,Gold,Growth"', "F2:F5000", "Bucket", "Cash, Bonds, Gold or Growth")
    _dropdown(ws, '"CHF,EUR,GBP"', "H2:H5000", "Currency", "CHF, EUR or GBP")
    sheet(wb, "Flows", ["Year", "Income_Received", "Spending_Actual", "Withdrawn_From_Capital", "Note"], flow_rows,
          {"Note": 50}, {"Income_Received": CHF, "Spending_Actual": CHF, "Withdrawn_From_Capital": CHF})
    ws = sheet(wb, "Sales", ["Sale_Date", "Pot", "Holding", "ISIN", "Bucket", "Purchase_Date", "Proceeds_CHF", "Cost_CHF", "Note"],
               sale_rows, {"Pot": 24, "Holding": 34, "Note": 40}, {"Proceeds_CHF": CHF, "Cost_CHF": CHF})
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = row[5].number_format = "dd.mm.yyyy"
    _dropdown(ws, '"' + ",".join(POT_NAMES) + '"', "B2:B5000", "Unknown pot", "Pick a pot: " + ", ".join(POT_NAMES))
    instructions(wb, PENSION_INSTR + (["", "THIS FILE CONTAINS EXAMPLE NUMBERS ONLY (dev)."] if example else []))
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    if example:
        _example_years(path)


def _example_years(path):
    """Example: year ends 2027 (good for shares) and 2028 (bad for shares, good for gold), starting from
    the split the plan makes of the Start sheet."""
    from openpyxl import load_workbook
    from pension import model as pm
    p = pm.load(path)
    sp = p["initial"]["split"]
    w = {c["year"]: c["withdrawal"] for c in p["cash_plan"]}
    lines = [  # pot, account, holding, isin, bucket, currency, start value
        (MANAGED_POT, "ZKB", "Savings account (cash bucket)", "", "Cash", "CHF", sp["Cash"]),
        (MANAGED_POT, "Saxo", "iShares Swiss Domestic Gov Bond 1-3", "CH0102530786", "Bonds", "CHF", sp["Bonds"] / 2),
        (MANAGED_POT, "Saxo", "iShares Core CHF Corporate Bond", "CH0226976816", "Bonds", "CHF", sp["Bonds"] / 2),
        (MANAGED_POT, "Saxo", "Physical gold ETF (CHF)", "GOLD-ETF", "Gold", "CHF", sp["Gold"]),
        (MANAGED_POT, "Saxo", "World equity ETF (CHF on SIX)", "WORLD-ETF", "Growth", "CHF", sp["Growth"] * 0.6),
        (MANAGED_POT, "Saxo", "UBS ETF SPI", "CH0131872431", "Growth", "CHF", sp["Growth"] * 0.4),
    ]
    # the Start sheet's own items (not traded): one line each, under the name given in the Start sheet
    for ln in p["initial"]["lines"]:
        if ln["kind"] in ("Hold", "Locked") and ln["value"]:
            lines.append((ln["item"], "", ln["item"], "", ln["bucket"], ln["currency"], ln["value"]))
    ret = {2027: {"Cash": 0.005, "Bonds": 0.015, "Gold": 0.03, "Growth": 0.11},
           2028: {"Cash": 0.005, "Bonds": 0.01, "Gold": 0.18, "Growth": -0.12}}
    vals, cost = {2026: [x[6] for x in lines]}, {2026: [x[6] for x in lines]}
    sold = 0.0
    for y in (2027, 2028):
        v = [vals[y - 1][i] * (1 + ret[y][x[4]]) for i, x in enumerate(lines)]
        c = list(cost[y - 1])
        if y == 2028:                                   # Jan 2028, after a good 2027: cash refilled from the world ETF
            sold = max(lines[0][6] - vals[2027][0], 0)
            v[0] += sold
            v[4] -= sold
            c[4] -= sold * cost[y - 1][4] / vals[y - 1][4]
        v[0] -= w.get(y, 0)                             # the year's withdrawal comes out of cash
        vals[y], cost[y] = [round(x) for x in v], [round(x) for x in c]
    wb = load_workbook(path)
    ws = wb["Capital"]
    for y in (2027, 2028):
        for i, (pot, acc, name, isin, b, ccy, _) in enumerate(lines):
            if ccy == "CHF":
                ws.append([y, pot, acc, name, isin, b, vals[y][i], None, None, None if b == "Cash" else cost[y][i]])
            else:
                ws.append([y, pot, acc, name, isin, b, None, ccy, vals[y][i], None])
    for r in range(2, ws.max_row + 1):
        for col in (7, 9, 10):
            ws.cell(row=r, column=col).number_format = CHF
    ws = wb["Sales"]
    for r in ([dt.date(2028, 1, 15), MANAGED_POT, "World equity ETF (CHF on SIX)", "WORLD-ETF", "Growth",
               dt.date(2026, 12, 15), round(sold), round(sold * 0.9), "Yearly cash refill after a good year"],
              [dt.date(2028, 9, 10), MANAGED_POT, "UBS ETF SPI", "CH0131872431", "Growth",
               dt.date(2028, 5, 2), 2000, 1900, "Example of a too-short holding (flagged)"]):
        ws.append(r)
        ws.cell(row=ws.max_row, column=1).number_format = ws.cell(row=ws.max_row, column=6).number_format = "dd.mm.yyyy"
    ws = wb["Flows"]
    for r in range(2, ws.max_row + 1):
        if ws.cell(row=r, column=1).value == 2028:
            ws.cell(row=r, column=4).value = None       # withdrawn = spending - income
    wb.save(path)


# ------------------------------------------------------------------ expense workbook
LOCATION = ["CH"] * 4 + ["GR"] * 6 + ["CH"] * 2


def budget_rows():
    """The first-cut budget (CHF per month) for 2 adults: CH months Nov-Apr, Greece May-Oct."""
    ch = [m for m in range(12) if LOCATION[m] == "CH"]
    gr = [m for m in range(12) if LOCATION[m] == "GR"]

    def by(ch_val, gr_val):
        return [ch_val if LOCATION[m] == "CH" else gr_val for m in range(12)]

    def at(month_vals):
        v = [0] * 12
        for m, x in month_vals.items():
            v[m - 1] = x
        return v

    rows = [
        ("Rent (incl. water, heating)", "Swiss flat", [1400] * 12),
        ("Electricity CH", "Swiss flat", by(60, 15)),
        ("Internet, TV, phones", "Swiss flat", [240] * 12),
        ("Radio/TV fee (Serafe)", "Swiss flat", at({1: 335})),
        ("Household & liability insurance", "Swiss flat", at({1: 450})),
        ("Groceries & household", "Living", by(900, 523)),
        ("Eating out", "Living", by(240, 309)),
        ("Personal (clothing, hairdresser, pharmacy)", "Living", by(300, 238)),
        ("Outings & hobbies", "Living", by(200, 143)),
        ("Greece: electricity, water", "Greece", by(0, 100)),
        ("Greece: building fees, internet", "Greece", by(0, 61)),
        ("Greece: ENFIA, insurance, upkeep", "Greece", at({6: 380, 9: 560})),
        ("Health insurance", "Health", [1000] * 12),
        ("Health: own costs", "Health", [333] * 12),
        ("Car: fuel", "Car", [240] * 12),
        ("Car: insurance", "Car", at({1: 1400})),
        ("Car: road tax", "Car", at({2: 450})),
        ("Car: service, tyres, repairs", "Car", at({3: 900, 10: 600})),
        ("Car: vignette, parking", "Car", [20] * 12),
        ("Trip: drive to/from Greece", "Trips", at({5: 790, 10: 790})),
        ("Trip: UK", "Trips", at({11: 1570})),
        ("Trip: Sweden", "Trips", at({3: 1560})),
        ("Subscriptions (Netflix, Spotify)", "Other", [41] * 12),
        ("Gifts", "Other", at({12: 800})),
        ("Travel insurance", "Other", at({1: 150})),
        ("Household items", "Other", at({4: 500})),
        ("Unexpected", "Other", [288] * 12),
        ("Taxes (income & wealth)", "Taxes & reserves", [667] * 12),
        ("Car replacement reserve", "Taxes & reserves", [333] * 12),
    ]
    _ = (ch, gr)
    return rows


EXP_INSTR = [
    "Expense tracker - how to fill this workbook (one file per year: expenses_<year>.xlsx)",
    "Settings: Year, the tolerance for 'on target' (e.g. 5 = within +/-5% of budget), the EUR/CHF rate "
    "for expenses entered in euros, and optionally Closed_Through_Month (1-12). If blank, every month up "
    "to the latest expense entered counts as closed and gets a verdict.",
    "Months: where you are each month (CH or GR) - the dashboard compares Swiss and Greek months.",
    "Budget: one line per category with the planned CHF amount for each month. Group = Swiss flat, Living, "
    "Greece, Health, Car, Trips, Other, Taxes & reserves (or your own groups).",
    "Actuals: what you spent. Either one line per expense, or one line per category per month (e.g. from "
    "your bank and card statements). Enter Amount_CHF, or Amount_EUR, or Amount_GBP: EUR and GBP are "
    "converted at the rate of that date from the rates file set in config/settings.json (fx_file). The Category must match "
    "a Budget line exactly - pick it from the list.",
    "Save and close Excel, then press Reload in the dashboard.",
]


def expense_workbook(path, year, example):
    wb = Workbook()
    ws = sheet(wb, "Settings", ["Setting", "Value", "Note"],
               [["Year", year, "The year of this file"],
                ["Tolerance_pct", 5, "Within +/- this % of budget = on target"],
                ["EUR_CHF", 0.95, "Fallback rate for EUR, only if the rates file (config/settings.json) is missing"],
                ["GBP_CHF", 1.10, "Fallback rate for GBP, only if the rates file is missing"],
                ["Closed_Through_Month", None, "Optional: last month to judge (1-12); blank = automatic"]],
               {"Setting": 24, "Value": 12, "Note": 60}, first=True)
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=3):
        row[0].font = NOTE
    sheet(wb, "Months", ["Month", "Name", "Location"],
          [[i + 1, MONTHS[i], LOCATION[i]] for i in range(12)])
    rows = budget_rows()
    sheet(wb, "Budget", ["Category", "Group"] + MONTHS, [[c, g] + v for c, g, v in rows],
          {"Category": 40, "Group": 18}, {m: CHF for m in MONTHS})
    act = []
    if example:
        rnd = random.Random(7)
        for c, g, v in rows:
            for m in range(10):                      # Jan..Oct entered
                b = v[m]
                if b == 0:
                    continue
                f = 1.0 if g in ("Swiss flat", "Taxes & reserves") or c in ("Health insurance", "Car: insurance",
                                                                             "Car: road tax") else rnd.uniform(0.85, 1.15)
                if c == "Eating out" and LOCATION[m] == "GR":
                    f = rnd.uniform(1.15, 1.4)       # example: eating out in Greece above budget
                if c == "Health: own costs" and m == 2:
                    f = 3.2                          # example: a dental bill in March
                if c.startswith("Greece: electricity") and m in (6, 7):
                    f = 1.5                          # example: air conditioning in July and August
                amt = round(b * f, 2)
                if g == "Greece" or (LOCATION[m] == "GR" and g == "Living"):
                    act.append([dt.date(year, m + 1, 15), c, None, round(amt / 0.95, 2), None, "example (EUR)"])
                else:
                    act.append([dt.date(year, m + 1, 15), c, amt, None, None, "example"])
        act.append([dt.date(year, 3, 20), "Outings & hobbies", None, None, 45.0, "example (GBP): gift from the UK"])
    ws = sheet(wb, "Actuals", ["Date", "Category", "Amount_CHF", "Amount_EUR", "Amount_GBP", "Note"], act,
               {"Category": 40, "Note": 30}, {"Amount_CHF": "#,##0.00", "Amount_EUR": "#,##0.00", "Amount_GBP": "#,##0.00"})
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = "dd.mm.yyyy"
    # a drop-down with the budget categories for the Category column
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type="list", formula1=f"=Budget!$A$2:$A${len(rows) + 1}", allow_blank=True)
    dv.error, dv.errorTitle = "Pick a category from the Budget sheet", "Unknown category"
    ws.add_data_validation(dv)
    dv.add("B2:B5000")
    instructions(wb, EXP_INSTR + (["", "THIS FILE CONTAINS EXAMPLE NUMBERS ONLY (dev)."] if example else []))
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description="Create templates, example (dev) data and empty prod files.")
    ap.add_argument("--dev-reset", action="store_true", help="rebuild the dev example files even if they exist")
    ap.add_argument("--year", type=int, default=EXAMPLE_YEAR, help="year for the expense files (default %(default)s)")
    a = ap.parse_args()
    made = []
    TEMPLATES.mkdir(parents=True, exist_ok=True)
    pt, et = TEMPLATES / "pension_plan_template.xlsx", TEMPLATES / "expenses_template.xlsx"
    pension_workbook(pt, example=False)
    expense_workbook(et, a.year, example=False)
    made += [pt, et]
    dp, de = pension_file("dev"), data_dir("dev", "expenses") / f"expenses_{a.year}.xlsx"
    if a.dev_reset or not dp.exists():
        pension_workbook(dp, example=True)
        made.append(dp)
    if a.dev_reset or not de.exists():
        expense_workbook(de, a.year, example=True)
        made.append(de)
    pp, pe = pension_file("prod"), data_dir("prod", "expenses") / f"expenses_{a.year}.xlsx"
    for src, dst in ((pt, pp), (et, pe)):
        if not dst.exists():
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(src, dst)
            made.append(dst)
    from common.fx import SETTINGS_FILE, write_default_settings
    if write_default_settings():
        made.append(SETTINGS_FILE)
    for p in made:
        print("written:", p)
    print("Prod files are never overwritten. Fill data/prod with your real numbers.")


if __name__ == "__main__":
    main()
