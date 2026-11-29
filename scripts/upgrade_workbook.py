#!/usr/bin/env python3
"""
Brings an existing pension workbook up to the current template, keeping everything you entered.

    python scripts\\upgrade_workbook.py            upgrade data\\prod\\pension\\pension_plan.xlsx
    python scripts\\upgrade_workbook.py --env dev  the dev one instead

What it does (nothing is ever deleted or overwritten):
  - first saves a backup next to it: pension_plan.backup_<date>_<time>.xlsx
  - Settings: adds the settings that are missing, with the template's value and note
              (your existing values stay as they are)
  - adds the sheets Pensions and Pots with the template's names (UK Pension 1, UK Pension 2,
    Greek Pension; UK Pension Pot 1, UK Pension Pot 2, Swiss Portfolio, Swiss Locked Account),
    amounts left blank for you to fill in - only if those sheets do not exist yet
  - Capital: adds the columns Pot, Currency and Value if missing (your rows stay; give each
    row its pot - pick it from the list); Sales: adds the column Pot
  - replaces the Instructions sheet with the current one

Close the workbook in Excel first. The dashboard reads the file again when you press Reload.
"""
import argparse
import datetime as dt
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from openpyxl import load_workbook  # noqa: E402
from openpyxl.styles import Alignment  # noqa: E402

from common.paths import pension_file  # noqa: E402
from make_example_data import (CHF, FILL, HEAD, NOTE, PENSION_INSTR, PENSION_SETTINGS, PENSIONS, POTS,  # noqa: E402
                               _dropdown, instructions, sheet)

ORDER = ["Settings", "Pensions", "Pots", "Capital", "Flows", "Sales", "Instructions"]


def header(ws):
    return [str(c.value).strip() if c.value is not None else "" for c in ws[1]]


def add_column(ws, name, width=14, fmt=None):
    cols = header(ws)
    if name in cols:
        return False
    i = len([c for c in cols if c]) + 1
    c = ws.cell(row=1, column=i, value=name)
    c.font, c.fill, c.alignment = HEAD, FILL, Alignment(vertical="center")
    ws.column_dimensions[c.column_letter].width = width
    if fmt:
        for r in range(2, ws.max_row + 1):
            ws.cell(row=r, column=i).number_format = fmt
    return True


def upgrade(path):
    done = []
    wb = load_workbook(path)

    st = wb["Settings"]
    have = {str(r[0].value).strip() for r in st.iter_rows(min_row=2) if r[0].value}
    for key, val, note in PENSION_SETTINGS:
        if key not in have:
            st.append([key, val, note])
            st.cell(row=st.max_row, column=3).font = NOTE
            done.append(f"Settings: added {key}" + (f" = {val}" if val is not None else " (left blank: see its note)"))

    if "Pensions" not in wb.sheetnames:
        ws = sheet(wb, "Pensions", ["Pension", "Currency", "Annual_Amount", "Start_Date", "End_Date", "Inflation_Linked", "Note"],
                   [[n, c, None, d, None, l, note] for n, c, d, l, note in PENSIONS],
                   {"Pension": 24, "Annual_Amount": 15, "Note": 40}, {"Annual_Amount": CHF})
        for row in ws.iter_rows(min_row=2):
            row[3].number_format = row[4].number_format = "dd.mm.yyyy"
        _dropdown(ws, '"CHF,EUR,GBP"', "B2:B50", "Currency", "CHF, EUR or GBP")
        _dropdown(ws, '"Yes,No"', "F2:F50", "Inflation linked", "Yes or No")
        done.append("added the Pensions sheet (" + ", ".join(p[0] for p in PENSIONS) + "): fill in Annual_Amount")

    if "Pots" not in wb.sheetnames:
        ws = sheet(wb, "Pots", ["Pot", "Country", "Role", "Locked_Until", "Note"], [list(p) for p in POTS],
                   {"Pot": 26, "Note": 80})
        for row in ws.iter_rows(min_row=2):
            row[3].number_format = "dd.mm.yyyy"
        _dropdown(ws, '"Managed,Hold"', "C2:C50", "Role", "Managed or Hold")
        done.append("added the Pots sheet (" + ", ".join(p[0] for p in POTS) + ")")

    npots = max(wb["Pots"].max_row - 1, 1)
    cap = wb["Capital"]
    for name, width, fmt in (("Pot", 24, None), ("Currency", 10, None), ("Value", 14, CHF)):
        if add_column(cap, name, width, fmt):
            done.append(f"Capital: added the column {name}")
            col = cap.cell(row=1, column=header(cap).index(name) + 1).column_letter
            if name == "Pot":
                _dropdown(cap, f"=Pots!$A$2:$A${npots + 1}", f"{col}2:{col}5000", "Unknown pot", "Pick a pot from the Pots sheet")
            elif name == "Currency":
                _dropdown(cap, '"CHF,EUR,GBP"', f"{col}2:{col}5000", "Currency", "CHF, EUR or GBP")
    if "Sales" in wb.sheetnames:
        sa = wb["Sales"]
        if add_column(sa, "Pot", 24):
            done.append("Sales: added the column Pot")
            col = sa.cell(row=1, column=header(sa).index("Pot") + 1).column_letter
            _dropdown(sa, f"=Pots!$A$2:$A${npots + 1}", f"{col}2:{col}5000", "Unknown pot", "Pick a pot from the Pots sheet")

    pot_col = header(cap).index("Pot") + 1
    missing = sum(1 for r in range(2, cap.max_row + 1)
                  if cap.cell(row=r, column=1).value not in (None, "") and cap.cell(row=r, column=pot_col).value in (None, ""))
    if missing:
        done.append(f"Capital: {missing} row(s) have no Pot yet - pick one for each (until then they show as '(no pot given)')")
    inc = next((r[1].value for r in st.iter_rows(min_row=2) if str(r[0].value).strip() == "Annual_Income"), None)
    if done and inc not in (None, "", 0):
        done.append(f"Settings: Annual_Income is {inc}. Once your pensions are in the Pensions sheet, set it to 0 "
                    "(or to other income only), or they are counted twice")
    if "Instructions" in wb.sheetnames:
        del wb["Instructions"]
    instructions(wb, PENSION_INSTR)
    wb._sheets.sort(key=lambda w: ORDER.index(w.title) if w.title in ORDER else len(ORDER))
    wb.active = 0
    wb.save(path)
    return done


def main():
    ap = argparse.ArgumentParser(description="Bring a pension workbook up to the current template (keeps your data).")
    ap.add_argument("--env", choices=["prod", "dev"], default="prod")
    a = ap.parse_args()
    path = pension_file(a.env)
    if not path.exists():
        raise SystemExit(f"{path} does not exist: run  python scripts\\make_example_data.py  first.")
    stamp = f"{dt.datetime.now():%Y%m%d_%H%M%S}"
    backup = path.with_name(f"{path.stem}.backup_{stamp}{path.suffix}")
    n = 1
    while backup.exists():                       # never overwrite an earlier backup
        backup = path.with_name(f"{path.stem}.backup_{stamp}_{n}{path.suffix}")
        n += 1
    try:
        shutil.copyfile(path, backup)
        done = upgrade(path)
    except PermissionError:
        raise SystemExit(f"{path.name} is open in Excel: close it and run this again.")
    print(f"Backup: {backup}")
    if done:
        print(f"Upgraded {path}:")
        for d in done:
            print("  -", d)
        print("\nNext: open it in Excel, fill in the Pensions amounts, check the Pots, and give each Capital row its Pot.")
    else:
        print(f"{path} already matches the template: nothing to do.")


if __name__ == "__main__":
    main()
