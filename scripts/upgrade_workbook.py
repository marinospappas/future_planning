#!/usr/bin/env python3
"""
Brings an existing pension workbook up to the current template, keeping everything you entered.

    python scripts\\upgrade_workbook.py            upgrade data\\prod\\pension\\pension_plan.xlsx
    python scripts\\upgrade_workbook.py --env dev  the dev one instead

What it does (nothing is ever deleted or overwritten):
  - first saves a backup next to it: pension_plan.backup_<date>_<time>.xlsx
  - Settings: adds the settings that are missing, with the template's value and note
              (your existing values stay as they are)
  - adds the sheets Pensions (and, to an existing Pensions sheet, any template pension it does not
    have yet) and Start (the five start values: UK Growth Fund, UK Bonds Fund, Swiss Pension
    Capital, Swiss 3rd Pillar Capital, Swiss Cash, Swiss Locked Account) - the Start sheet replaces
    the older Pots sheet; to an existing Start sheet it adds missing lines and the Locked_Until column;
    amounts left blank for you to fill in
  - Capital and Sales: adds the columns Pot (with the list UK Growth Fund, UK Bonds Fund,
    Swiss Portfolio), Currency and Value if missing; your rows stay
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
from make_example_data import (CHF, FILL, HEAD, NOTE, PENSION_INSTR, PENSION_SETTINGS, PENSIONS, POT_NAMES,  # noqa: E402
                               START, START_HEAD, start_rows,
                               _dropdown, instructions, sheet)

ORDER = ["Settings", "Pensions", "Start", "Pots", "Capital", "Flows", "Sales", "Instructions"]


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
    cur = {str(r[0].value).strip(): r for r in st.iter_rows(min_row=2) if r[0].value}
    for key, val, note in PENSION_SETTINGS:
        if key not in have:
            if key == "Plan_Start_Date" and "Plan_Start_Year" in cur:   # the start year becomes a date: same start
                import datetime as dt
                try:
                    val = dt.datetime(int(cur["Plan_Start_Year"][1].value) + 1, 1, 1)
                except (TypeError, ValueError):
                    val = None
                cur["Plan_Start_Year"][2].value = "Not used any more: Plan_Start_Date replaces it (you can delete this line)"
            if key == "Plan_End_Date" and "Horizon_Years" in cur:   # the horizon becomes a date: same end as before
                import datetime as dt
                try:
                    val = dt.datetime(int(cur["Plan_Start_Year"][1].value) + int(cur["Horizon_Years"][1].value), 12, 31)
                except (KeyError, TypeError, ValueError):
                    val = None
                cur["Horizon_Years"][2].value = "Not used any more: Plan_End_Date replaces it (you can delete this line)"
            st.append([key, val, note])
            st.cell(row=st.max_row, column=3).font = NOTE
            if key in ("Plan_End_Date", "Plan_Start_Date"):
                st.cell(row=st.max_row, column=2).number_format = "dd.mm.yyyy"
            done.append(f"Settings: added {key}" + (f" = {val:%d.%m.%Y}" if hasattr(val, "strftime") else f" = {val}" if val is not None else " (left blank: see its note)"))

    if "Pensions" not in wb.sheetnames:
        ws = sheet(wb, "Pensions", ["Pension", "Currency", "Annual_Amount", "Start_Date", "End_Date", "Inflation_Linked", "Note", "Person"],
                   [[n, c, None, d, None, l, note, 1] for n, c, d, l, note in PENSIONS],
                   {"Pension": 24, "Annual_Amount": 15, "Note": 40, "Person": 9}, {"Annual_Amount": CHF})
        for row in ws.iter_rows(min_row=2):
            row[3].number_format = row[4].number_format = "dd.mm.yyyy"
        _dropdown(ws, '"CHF,EUR,GBP"', "B2:B50", "Currency", "CHF, EUR or GBP")
        _dropdown(ws, '"Yes,No"', "F2:F50", "Inflation linked", "Yes or No")
        done.append("added the Pensions sheet (" + ", ".join(p[0] for p in PENSIONS) + "): fill in Annual_Amount")
    else:                                        # existing sheet: add template pensions it does not have yet
        ws = wb["Pensions"]
        if add_column(ws, "Person", 9):
            col = ws.cell(row=1, column=header(ws).index("Person") + 1).column_letter
            for r in range(2, ws.max_row + 1):
                if ws.cell(row=r, column=1).value:
                    ws[f"{col}{r}"] = 1
            done.append("Pensions: added the column Person (all set to 1): put who receives each pension - "
                        "initials (e.g. M or E) or 1 and 2")
        for dv in list(ws.data_validations.dataValidation):     # an earlier version allowed only 1 or 2
            if str(dv.formula1) == '"1,2"':
                ws.data_validations.dataValidation.remove(dv)
        names = {str(r[0].value).strip().lower() for r in ws.iter_rows(min_row=2) if r[0].value}
        for n, c, d, l, note in PENSIONS:
            if n.lower() not in names:
                h = header(ws)
                row = {"Pension": n, "Currency": c, "Start_Date": d, "Inflation_Linked": l, "Note": note, "Person": 1}
                ws.append([row.get(col) for col in h])
                r = ws.max_row
                ws.cell(row=r, column=3).number_format = CHF
                ws.cell(row=r, column=4).number_format = ws.cell(row=r, column=5).number_format = "dd.mm.yyyy"
                done.append(f"Pensions: added {n} ({c}) - fill in its Annual_Amount "
                            "(if you had renamed it, delete this new line)")

    if "Start" not in wb.sheetnames:
        ws = sheet(wb, "Start", START_HEAD, start_rows(False), {"Item": 26, "Kind": 16, "Value": 14, "Note": 80}, {"Value": CHF})
        for row in ws.iter_rows(min_row=2):
            row[5].number_format = "dd.mm.yyyy"
        _dropdown(ws, '"Hold,Pension (taxed),Locked,Cash"', "B2:B50", "Kind", "Hold, Pension (taxed), Locked or Cash")
        _dropdown(ws, '"CHF,EUR,GBP"', "C2:C50", "Currency", "CHF, EUR or GBP")
        _dropdown(ws, '"Growth,Bonds,Gold,Cash"', "E2:E50", "Bucket", "Growth, Bonds, Gold or Cash (Hold items)")
        done.append("added the Start sheet (UK Growth Fund, UK Bonds Fund, Swiss Pension Capital, Swiss 3rd Pillar "
                    "Capital, Swiss Cash): enter the five start values")
    else:                                        # existing Start sheet: new columns and lines
        ws = wb["Start"]
        if add_column(ws, "Locked_Until", 13, "dd.mm.yyyy"):
            done.append("Start: added the column Locked_Until")
        h = header(ws)
        names = {str(r[0].value).strip().lower() for r in ws.iter_rows(min_row=2) if r[0].value}
        for n, k, c, b, lk, note in START:
            if n.lower() not in names:
                row = {"Item": n, "Kind": k, "Currency": c, "Bucket": b or None, "Locked_Until": lk, "Note": note}
                ws.append([row.get(col) for col in h])
                ws.cell(row=ws.max_row, column=h.index("Locked_Until") + 1).number_format = "dd.mm.yyyy"
                done.append(f"Start: added {n} ({k}) - enter its Value")
        for dv in list(ws.data_validations.dataValidation):
            if "Pension (taxed)" in str(dv.formula1) and "Locked" not in str(dv.formula1):
                ws.data_validations.dataValidation.remove(dv)
                _dropdown(ws, '"Hold,Pension (taxed),Locked,Cash"', f"B2:B50", "Kind", "Hold, Pension (taxed), Locked or Cash")
    if "Pots" in wb.sheetnames:
        done.append("the Pots sheet is no longer used (the Start sheet replaces it): you can delete it")

    pot_list = '"' + ",".join(POT_NAMES) + '"'

    def repoint(ws, col):                     # the Pot drop-down: the new pot names
        for dv in list(ws.data_validations.dataValidation):
            f = str(dv.formula1 or "")
            if f.startswith("=Pots!") or "Swiss Portfolio" in f:
                ws.data_validations.dataValidation.remove(dv)
        _dropdown(ws, pot_list, f"{col}2:{col}5000", "Unknown pot", "Pick a pot: " + ", ".join(POT_NAMES))

    cap = wb["Capital"]
    for name, width, fmt in (("Pot", 24, None), ("Currency", 10, None), ("Value", 14, CHF)):
        if add_column(cap, name, width, fmt):
            done.append(f"Capital: added the column {name}")
            if name == "Currency":
                col = cap.cell(row=1, column=header(cap).index(name) + 1).column_letter
                _dropdown(cap, '"CHF,EUR,GBP"', f"{col}2:{col}5000", "Currency", "CHF, EUR or GBP")
    if not any(pot_list.strip('"') in str(dv.formula1) for dv in cap.data_validations.dataValidation):
        repoint(cap, cap.cell(row=1, column=header(cap).index("Pot") + 1).column_letter)
    if "Sales" in wb.sheetnames:
        sa = wb["Sales"]
        if add_column(sa, "Pot", 24):
            done.append("Sales: added the column Pot")
        if not any(pot_list.strip('"') in str(dv.formula1) for dv in sa.data_validations.dataValidation):
            repoint(sa, sa.cell(row=1, column=header(sa).index("Pot") + 1).column_letter)
    pot_col = header(cap).index("Pot") + 1
    start_year = next((r[1].value for r in st.iter_rows(min_row=2) if str(r[0].value).strip() == "Plan_Start_Year"), None)
    in_start = sum(1 for r in range(2, cap.max_row + 1) if start_year and cap.cell(row=r, column=1).value == start_year)
    if in_start:
        done.append(f"Capital: {in_start} line(s) for the start year {start_year} - while they are there they are used "
                    "instead of the Start sheet; delete them to let the plan do the start")
    missing = sum(1 for r in range(2, cap.max_row + 1)
                  if cap.cell(row=r, column=1).value not in (None, "", start_year)
                  and cap.cell(row=r, column=pot_col).value in (None, ""))
    if missing:
        done.append(f"Capital: {missing} later row(s) have no Pot - pick one ({', '.join(POT_NAMES)})")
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
        print("\nNext: open it in Excel. In the Start sheet enter the start values; in Pensions the yearly amounts. "
              "The plan takes off the withdrawal tax and splits the Swiss Portfolio itself; the Pension page shows "
              "every step. The Capital sheet is only for later year ends.")
    else:
        print(f"{path} already matches the template: nothing to do.")


if __name__ == "__main__":
    main()
