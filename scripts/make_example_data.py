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
    ("Plan_Start_Year", None, "Year whose year-end values (Capital sheet) are the starting point"),
    ("Horizon_Years", 30, "How many years the money must last"),
    ("Annual_Income", None, "Regular income per year (pensions etc.), today's CHF"),
    ("Annual_Spending_Plan", None, "Planned spending per year incl. taxes, today's CHF (from the expense budget)"),
    ("Real_Return_pct", 3, "Expected return after inflation and fund costs, % a year"),
    ("Inflation_pct", 1, "Expected inflation, % a year"),
    ("Cash_Years", 2, "Cash bucket: years of withdrawals"),
    ("Bond_Years", 5, "Bond bucket: years of withdrawals"),
    ("Safety_Floor_Years", 3, "Cash + bonds should not fall below this many years"),
    ("Net_Taxable_Income", None, "Net taxable income from the tax return (for the gains check)"),
    ("Gains_Limit_pct", 50, "Realized gains should stay below this % of net income"),
    ("Min_Holding_Months", 6, "Hold every position at least this long before selling"),
    ("Turnover_Multiple", 5, "Buys + sells per year at most this multiple of the capital"),
]
PENSION_INSTR = [
    "Pension and investment plan - how to fill this workbook",
    "Settings: the plan. Amounts in today's francs; the dashboard adds inflation for later years.",
    "Capital: one line per holding at each YEAR END (31 Dec), from your Saxo statement and bank balances. "
    "Bucket = Cash, Bonds or Growth. Cost_Basis_CHF = what you paid (for the gains check). "
    "The first year (Plan_Start_Year) is the starting point; add the lines for each new year end.",
    "Flows: per year the income received and the spending. Leave Spending_Actual blank to take it from "
    "that year's expense tracker. Leave Withdrawn_From_Capital blank to use spending minus income.",
    "Sales: every sale of an investment, with purchase date and cost, so the dashboard can check the "
    "6-month holding period, the gains limit and the turnover limit.",
    "The dashboard reads this file every time you press Reload: save it (and close Excel) after editing.",
]


def pension_workbook(path, example):
    wb = Workbook()
    st = [list(r) for r in PENSION_SETTINGS]
    if example:
        vals = {"Plan_Start_Year": 2026, "Annual_Income": 50000, "Annual_Spending_Plan": 84000,
                "Net_Taxable_Income": 45000}
        for r in st:
            if r[0] in vals:
                r[1] = vals[r[0]]
    ws = sheet(wb, "Settings", ["Setting", "Value", "Note"], st, {"Setting": 24, "Value": 14, "Note": 80}, first=True)
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=3):
        row[0].font = NOTE
    cap_rows, flow_rows, sale_rows = [], [], []
    if example:
        h = [("Saxo", "iShares Swiss Domestic Gov Bond 1-3", "CH0102530786", "Bonds"),
             ("Saxo", "iShares Core CHF Corporate Bond", "CH0226976816", "Bonds"),
             ("Saxo", "World equity ETF (CHF on SIX)", "WORLD-ETF", "Growth"),
             ("Saxo", "UBS ETF SPI", "CH0131872431", "Growth")]
        snap = {2026: [68000, 85000, 85000, 337200, 224800],     # start: CHF 800,000
                2027: [33660, 86700, 85000, 377664, 238288],     # a good year for shares
                2028: [33360, 87400, 86000, 291519, 214459]}     # a bad year for shares
        cost = {2026: [68000, 85000, 85000, 337200, 224800],
                2027: [33660, 85000, 85000, 337200, 224800],
                2028: [33360, 85000, 85000, 306217, 224800]}
        for y, v in snap.items():
            cap_rows.append([y, "ZKB", "Savings account (cash bucket)", "", "Cash", v[0], cost[y][0]])
            for i, (acc, name, isin, b) in enumerate(h, 1):
                cap_rows.append([y, acc, name, isin, b, v[i], cost[y][i]])
        flow_rows = [[2027, 50500, None, None, "Spending from the expense tracker"],
                     [2028, 51000, 86000, 35000, "Example: spending above plan"]]
        sale_rows = [[dt.date(2028, 1, 15), "World equity ETF (CHF on SIX)", "WORLD-ETF", "Growth",
                      dt.date(2026, 12, 15), 34700, 30983, "Yearly cash refill after a good year"],
                     [dt.date(2028, 9, 10), "UBS ETF SPI", "CH0131872431", "Growth",
                      dt.date(2028, 5, 2), 2000, 1900, "Example of a too-short holding (flagged)"]]
    sheet(wb, "Capital", ["Year", "Account", "Holding", "ISIN", "Bucket", "Value_CHF", "Cost_Basis_CHF"], cap_rows,
          {"Holding": 38, "ISIN": 16}, {"Value_CHF": CHF, "Cost_Basis_CHF": CHF})
    sheet(wb, "Flows", ["Year", "Income_Received", "Spending_Actual", "Withdrawn_From_Capital", "Note"], flow_rows,
          {"Note": 40}, {"Income_Received": CHF, "Spending_Actual": CHF, "Withdrawn_From_Capital": CHF})
    ws = sheet(wb, "Sales", ["Sale_Date", "Holding", "ISIN", "Bucket", "Purchase_Date", "Proceeds_CHF", "Cost_CHF", "Note"],
               sale_rows, {"Holding": 34, "Note": 40}, {"Proceeds_CHF": CHF, "Cost_CHF": CHF})
    for row in ws.iter_rows(min_row=2):
        row[0].number_format = row[4].number_format = "dd.mm.yyyy"
    instructions(wb, PENSION_INSTR + (["", "THIS FILE CONTAINS EXAMPLE NUMBERS ONLY (dev)."] if example else []))
    path.parent.mkdir(parents=True, exist_ok=True)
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
