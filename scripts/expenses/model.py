"""
Expense tracker: budget against actual spending, per category and month.

Input: data/<env>/expenses/expenses_<year>.xlsx with four sheets
    Settings  Setting | Value       Year, Tolerance_pct, EUR_CHF and GBP_CHF (fallback rates),
                                  Closed_Through_Month (optional)
    Months    Month | Name | Location     1..12, Jan..Dec, CH or GR (where you are that month)
    Budget    Category | Group | Jan .. Dec     the planned amount in CHF per month
    Actuals   Date | Category | Amount_CHF | Amount_EUR | Amount_GBP | Note
              one line per expense or one line per category and month. Give CHF, or EUR, or GBP:
              EUR and GBP are converted at the rate of the expense date from the markets project's
              fx_closes.csv (see common/fx.py and config/settings.json), or at the Settings rates
              if that file is missing. Categories must match the Budget sheet.

A month counts as "closed" (and gets an on target / over / under verdict) up to
Closed_Through_Month, or, if that is blank, up to the month of the latest expense entered.
"""
import calendar
import datetime as dt

from common.fx import Converter
from common.sheets import SheetError, blank, num, read_settings, read_sheet, to_date

DAY_TO_DAY = ("Living", "Greece")       # groups that depend on where you are (for the CH/GR comparison)
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def verdict(actual, budget, tol):
    """'on target', 'over' or 'under' (tol = allowed difference as a fraction, e.g. 0.05)."""
    if budget <= 0:
        return "over" if actual > 0.5 else "on target"
    d = (actual - budget) / budget
    return "over" if d > tol else "under" if d < -tol else "on target"


def load(path):
    st = read_settings(path)
    name_year = path.stem.split("_")[-1]
    name_year = int(name_year) if name_year.isdigit() else 0
    year = int(num(st.get("Year"), 0)) or name_year
    tol = num(st.get("Tolerance_pct"), 5) / 100
    eur = num(st.get("EUR_CHF"), 0.95)
    fx = Converter({"EUR": eur, "GBP": num(st.get("GBP_CHF"), 1.10)})

    mdf = read_sheet(path, "Months", ["Month", "Location"])
    loc = {int(num(m)): str(l).strip().upper() for m, l in zip(mdf["Month"], mdf["Location"]) if not blank(m)}
    locations = [loc.get(m, "CH") for m in range(1, 13)]

    bdf = read_sheet(path, "Budget", ["Category", "Group"] + MONTHS)
    cats, order = {}, []
    for _, r in bdf.iterrows():
        if blank(r["Category"]):
            continue
        c = str(r["Category"]).strip()
        if c in cats:
            raise SheetError(f"{path.name}, Budget: the category '{c}' appears twice")
        cats[c] = {"category": c, "group": "Other" if blank(r["Group"]) else str(r["Group"]).strip(),
                   "budget": [num(r[m]) for m in MONTHS], "actual": [0.0] * 12}
        order.append(c)

    adf = read_sheet(path, "Actuals", ["Date", "Category", "Amount_CHF"])
    unknown, wrong_year, entries, latest, last_date = {}, 0, 0, 0, None
    for _, r in adf.iterrows():
        d = to_date(r["Date"])
        if d is None or blank(r["Category"]):
            continue
        if d.year != year:
            wrong_year += 1
            continue
        chf = num(r.get("Amount_CHF"), None) if not blank(r.get("Amount_CHF")) else None
        if chf is None and not blank(r.get("Amount_EUR")):
            chf = fx.chf(num(r.get("Amount_EUR")), "EUR", d)
        if chf is None and not blank(r.get("Amount_GBP")):
            chf = fx.chf(num(r.get("Amount_GBP")), "GBP", d)
        if chf is None:
            continue
        c = str(r["Category"]).strip()
        if c not in cats:
            unknown[c] = unknown.get(c, 0) + chf
            continue
        cats[c]["actual"][d.month - 1] += chf
        entries += 1
        latest = max(latest, d.month)
        last_date = d if last_date is None or d > last_date else last_date

    closed = int(num(st.get("Closed_Through_Month"), 0)) or latest
    closed = max(0, min(12, closed))

    rows = []
    for c in order:
        x = cats[c]
        b, a = x["budget"], x["actual"]
        b_ytd, a_ytd = sum(b[:closed]), sum(a[:closed])
        rows.append({
            "category": c, "group": x["group"], "budget": b, "actual": a,
            "status": [verdict(a[i], b[i], tol) if i < closed else None for i in range(12)],
            "budget_year": sum(b), "budget_ytd": b_ytd, "actual_ytd": a_ytd,
            "diff_ytd": a_ytd - b_ytd, "status_ytd": verdict(a_ytd, b_ytd, tol) if closed else None,
            "forecast_year": a_ytd + sum(b[closed:]),
        })

    mb = [sum(r["budget"][i] for r in rows) for i in range(12)]
    ma = [sum(r["actual"][i] for r in rows) for i in range(12)]
    month_rows = [{"month": i + 1, "name": MONTHS[i], "location": locations[i], "budget": mb[i], "actual": ma[i],
                   "closed": i < closed, "status": verdict(ma[i], mb[i], tol) if i < closed else None}
                  for i in range(12)]

    groups = {}
    for r in rows:
        g = groups.setdefault(r["group"], {"group": r["group"], "budget_year": 0, "budget_ytd": 0, "actual_ytd": 0,
                                            "forecast_year": 0})
        for k in ("budget_year", "budget_ytd", "actual_ytd", "forecast_year"):
            g[k] += r[k]
    for g in groups.values():
        g["status_ytd"] = verdict(g["actual_ytd"], g["budget_ytd"], tol) if closed else None

    def per_month(loc_code, which):
        ms = [m for m in month_rows if m["location"] == loc_code and (m["closed"] or which == "budget")]
        return (sum(m[which] for m in ms) / len(ms)) if ms else None

    day_to_day = [r for r in rows if r["group"] in DAY_TO_DAY]

    def living(loc_code, which):          # day-to-day costs only (living + Greece groups)
        ms = [i for i in range(12) if locations[i] == loc_code and (i < closed or which == "budget")]
        if not ms or not day_to_day:
            return None
        return sum(r[which][i] for r in day_to_day for i in ms) / len(ms)

    b_ytd, a_ytd = sum(mb[:closed]), sum(ma[:closed])
    total = {"budget_year": sum(mb), "budget_ytd": b_ytd, "actual_ytd": a_ytd, "diff_ytd": a_ytd - b_ytd,
             "status_ytd": verdict(a_ytd, b_ytd, tol) if closed else None,
             "forecast_year": a_ytd + sum(mb[closed:]),
             "forecast_vs_budget": a_ytd + sum(mb[closed:]) - sum(mb)}
    warnings = []
    if unknown:
        warnings.append("Actuals with categories not in the Budget sheet (not counted): "
                        + ", ".join(f"{k} (CHF {v:,.0f})" for k, v in unknown.items()))
    if name_year and year != name_year:
        warnings.append(f"The file is named {path.name} but its Settings sheet says Year {year} - "
                        f"change one so they match")
    if wrong_year:
        warnings.append(f"{wrong_year} of {wrong_year + entries} line(s) in Actuals are dated outside {year} "
                        f"and were skipped - check the Date column")
    # the month we are in now (only for the current year's file): spent so far against its budget
    today = dt.date.today()
    current = None
    if year == today.year:
        i = today.month - 1
        days = calendar.monthrange(year, today.month)[1]
        part = today.day / days
        cats_now = sorted(({"category": r["category"], "actual": r["actual"][i], "budget": r["budget"][i]}
                           for r in rows if r["actual"][i] or r["budget"][i]),
                          key=lambda x: (x["actual"], x["budget"]), reverse=True)
        current = {"month": today.month, "name": MONTHS[i], "location": locations[i], "day": today.day,
                   "days": days, "part": part, "spent": ma[i], "budget": mb[i],
                   "pace": ma[i] / part if part else None, "counted_as_closed": i < closed,
                   "top": cats_now[:5]}
    fxi = fx.info()
    if fxi["used"]["fallback"]:
        warnings.append(f"{fxi['used']['fallback']} EUR/GBP line(s) converted at the fallback rates in Settings "
                        f"(rates file {'not found' if not fxi['found'] else 'has no rate for that date'}: {fxi['file']})")
    return {
        "year": year, "file": path.name, "tolerance_pct": tol * 100, "eur_chf": eur, "fx": fxi, "closed_through": closed,
        "closed_name": MONTHS[closed - 1] if closed else None, "entries": entries,
        "last_entry": last_date, "current": current,
        "months": month_rows, "categories": rows, "groups": list(groups.values()), "total": total,
        "by_location": {loc_code: {"budget_month": per_month(loc_code, "budget"),
                                   "actual_month": per_month(loc_code, "actual"),
                                   "living_budget_month": living(loc_code, "budget"),
                                   "living_actual_month": living(loc_code, "actual"),
                                   "months": sum(1 for m in month_rows if m["location"] == loc_code)}
                        for loc_code in ("CH", "GR")},
        "warnings": warnings,
    }
