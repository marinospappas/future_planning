#!/usr/bin/env python3
"""
Records the state of the capital in the pension workbook (prod by default).

    python scripts\\year_state.py freeze               when the pension starts: write the start state
                                                       (the plan's split of the Start sheet) into the
                                                       Capital sheet - from then on it no longer changes
    python scripts\\year_state.py new-year             prepare the next year end: copy the last year
                                                       end's lines to the next year, values blank -
                                                       type in the 31 Dec values from your statements
    python scripts\\year_state.py new-year --year 2028 a given year end
    add --env dev to use the dev workbook

The state at 31 December of a year is the start of the next year: the dashboard always works from
the latest year end that has values.

Until you freeze, the start is provisional: it is recalculated from the Start sheet and the Settings
every time the dashboard reloads. Freezing writes it as lines for Plan_Start_Year into the Capital
sheet (those lines win over the Start sheet) and notes the date in Settings (Start_Frozen_On).
Nothing is ever overwritten: an existing year is left alone, and a backup is saved first.
Close the workbook in Excel before running this.
"""
import argparse
import datetime as dt
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from openpyxl import load_workbook  # noqa: E402

from common.paths import pension_file  # noqa: E402
from make_example_data import CHF, NOTE  # noqa: E402
from upgrade_workbook import add_column, header  # noqa: E402


def backup(path):
    stamp = f"{dt.datetime.now():%Y%m%d_%H%M%S}"
    b = path.with_name(f"{path.stem}.backup_{stamp}{path.suffix}")
    n = 1
    while b.exists():
        b = path.with_name(f"{path.stem}.backup_{stamp}_{n}{path.suffix}")
        n += 1
    shutil.copyfile(path, b)
    return b


def setting(wb, key):
    for r in wb["Settings"].iter_rows(min_row=2):
        if str(r[0].value).strip() == key:
            return r[1]
    return None


def years_in(ws):
    h = header(ws)
    yi = h.index("Year") + 1
    return {ws.cell(row=r, column=yi).value for r in range(2, ws.max_row + 1)} - {None, ""}


def write_row(ws, values):
    h = header(ws)
    ws.append([values.get(c) for c in h])
    r = ws.max_row
    for c in ("Value_CHF", "Value", "Cost_Basis_CHF"):
        if c in h:
            ws.cell(row=r, column=h.index(c) + 1).number_format = CHF


def freeze(path):
    from pension import model as pm
    p = pm.load(path)
    init = p.get("initial")
    wb = load_workbook(path)
    cap = wb["Capital"]
    start = p["start_year"]
    if start in years_in(cap) or (init or {}).get("ignored"):
        raise SystemExit(f"The Capital sheet already has lines for {start}: the start is frozen already. "
                         "Nothing was changed.")
    if not init or not init.get("holdings"):
        raise SystemExit("No start state to freeze: fill in the Start sheet first.")
    for c in ("Pot", "Currency", "Value", "Note"):
        add_column(cap, c, 24 if c in ("Pot", "Note") else 12, CHF if c == "Value" else None)
    today = dt.date.today()
    for h in init["holdings"]:
        local = h["currency"] != "CHF" and h.get("local_value") is not None
        write_row(cap, {"Year": start, "Pot": h["pot"], "Account": h.get("account") or "",
                        "Holding": h["holding"].replace(" (start, from the plan)", ""), "ISIN": h.get("isin") or "",
                        "Bucket": h["bucket"], "Value_CHF": None if local else round(h["value"], 2),
                        "Currency": h["currency"] if local else None, "Value": h["local_value"] if local else None,
                        "Cost_Basis_CHF": round(h["value"], 2) if h["pot"] == pm.MANAGED_POT and h["bucket"] != "Cash" else None,
                        "Note": f"start, frozen {today:%d.%m.%Y}"})
    cell = setting(wb, "Start_Frozen_On")
    if cell is None:
        wb["Settings"].append(["Start_Frozen_On", today, "Set by year_state.py freeze: the start no longer follows the Start sheet"])
        r = wb["Settings"].max_row
        wb["Settings"].cell(row=r, column=2).number_format = "dd.mm.yyyy"
        wb["Settings"].cell(row=r, column=3).font = NOTE
    else:
        cell.value = today
        cell.number_format = "dd.mm.yyyy"
    b = backup(path)
    wb.save(path)
    return start, len(init["holdings"]), init, b


def new_year(path, year=None):
    wb = load_workbook(path)
    cap = wb["Capital"]
    h = header(cap)
    have = sorted(y for y in years_in(cap) if isinstance(y, (int, float)))
    if not have:
        raise SystemExit("The Capital sheet has no year yet: freeze the start first (year_state.py freeze).")
    last = int(have[-1])
    year = year or last + 1
    if year in have:
        raise SystemExit(f"The Capital sheet already has lines for {year}: nothing was changed.")
    src = max(y for y in have if y < year)
    add_column(cap, "Note", 30)
    h = header(cap)
    rows = []
    for r in range(2, cap.max_row + 1):
        if cap.cell(row=r, column=h.index("Year") + 1).value == src:
            rows.append({c: cap.cell(row=r, column=i + 1).value for i, c in enumerate(h)})
    for v in rows:
        v = dict(v)
        v["Year"] = year
        v["Value_CHF"] = None
        v["Value"] = None
        v["Note"] = f"enter the 31.12.{year} value"
        write_row(cap, v)
    b = backup(path)
    wb.save(path)
    return src, year, len(rows), b


def main():
    ap = argparse.ArgumentParser(description="Freeze the start state, or prepare the next year end.")
    ap.add_argument("action", choices=["freeze", "new-year"])
    ap.add_argument("--year", type=int, help="new-year: the year end to prepare (default: the one after the last)")
    ap.add_argument("--env", choices=["prod", "dev"], default="prod")
    a = ap.parse_args()
    path = pension_file(a.env)
    if not path.exists():
        raise SystemExit(f"{path} does not exist.")
    try:
        if a.action == "freeze":
            start, n, init, b = freeze(path)
            print(f"Backup: {b}")
            print(f"Frozen: {n} line(s) for the start {start} written to the Capital sheet of {path.name}.")
            fmt = lambda v: f"{v:,.0f}".replace(",", "'")
            print(f"  Swiss Portfolio CHF {fmt(init['managed'])}: " + ", ".join(
                f"{k} {fmt(v)}" for k, v in init["split"].items() if v > 0.5))
            print("From now on the start no longer follows the Start sheet or the Settings.")
            print("Next: at the end of the year run  python scripts\\year_state.py new-year")
        else:
            src, year, n, b = new_year(path, a.year)
            print(f"Backup: {b}")
            print(f"Prepared {n} line(s) for 31.12.{year} (copied from {src}) in the Capital sheet, values blank.")
            print("Next: open the workbook, type in the 31 December values (Value_CHF, or Value for GBP/EUR), "
                  "rename or add holdings if you bought or sold, save and press Reload.")
    except PermissionError:
        raise SystemExit(f"{path.name} is open in Excel: close it and run this again.")


if __name__ == "__main__":
    main()
