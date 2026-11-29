"""
Pension and investment tracking: is the capital on track to last the planned number of years?

Input: data/<env>/pension/pension_plan.xlsx with four sheets
    Settings  Setting | Value
              Plan_Start_Year      the year whose year-end values are the starting point
              Horizon_Years        how many years the money must last (e.g. 30)
              Annual_Income        regular income per year, in today's francs (pensions etc.)
              Annual_Spending_Plan planned spending per year incl. taxes, in today's francs
              Real_Return_pct      expected return after inflation and fund costs (e.g. 3)
              Inflation_pct        expected inflation (e.g. 1)
              Cash_Years, Bond_Years, Safety_Floor_Years   bucket sizes in years of withdrawals
              Net_Taxable_Income, Gains_Limit_pct          realized gains limit (private investor)
              Min_Holding_Months, Turnover_Multiple        the other private-investor checks
    Capital   Year | Account | Holding | ISIN | Bucket | Value_CHF | Cost_Basis_CHF
              one line per holding at each year end; Bucket is Cash, Bonds or Growth
    Flows     Year | Income_Received | Spending_Actual | Withdrawn_From_Capital | Note
              Spending_Actual left blank -> taken from that year's expense tracker
              Withdrawn_From_Capital left blank -> Spending_Actual - Income_Received
    Sales     Sale_Date | Holding | ISIN | Bucket | Purchase_Date | Proceeds_CHF | Cost_CHF | Note

The verdict each year: the capital at year end against the capital REQUIRED to pay the planned
withdrawals for the remaining years (at the expected return). Above = on track (surplus),
below = not on track (deficit), with the withdrawal that would be sustainable from now on.
"""
from collections import defaultdict

from common.sheets import SheetError, blank, num, read_settings, read_sheet, to_date

DEFAULTS = {"Horizon_Years": 30, "Annual_Income": 0, "Annual_Spending_Plan": 0, "Real_Return_pct": 3,
            "Inflation_pct": 1, "Cash_Years": 2, "Bond_Years": 5, "Safety_Floor_Years": 3,
            "Net_Taxable_Income": 0, "Gains_Limit_pct": 50, "Min_Holding_Months": 6, "Turnover_Multiple": 5}


def _settings(path):
    raw = read_settings(path)
    s = {k: num(raw.get(k), v) for k, v in DEFAULTS.items()}
    s["Plan_Start_Year"] = int(num(raw.get("Plan_Start_Year"), 0))
    if not s["Plan_Start_Year"]:
        raise SheetError(f"{path.name}, Settings: Plan_Start_Year is missing")
    return s


def load(path, expenses_by_year=None):
    s = _settings(path)
    expenses_by_year = expenses_by_year or {}
    start, horizon = s["Plan_Start_Year"], int(s["Horizon_Years"])
    end = start + horizon
    infl, real = s["Inflation_pct"] / 100, s["Real_Return_pct"] / 100
    nom = (1 + real) * (1 + infl) - 1
    gap0 = s["Annual_Spending_Plan"] - s["Annual_Income"]

    def planned_w(y):                         # planned withdrawal in year y, in that year's francs
        return gap0 * (1 + infl) ** (y - start) if start < y <= end else 0.0

    def required(y):                          # capital needed at the end of year y
        return sum(planned_w(y + k) / (1 + nom) ** (k - 1) for k in range(1, end - y + 1))

    def sustainable(capital, y):              # first-year withdrawal (rising with inflation) the capital supports
        n = end - y
        if n <= 0:
            return capital
        f = sum(((1 + infl) / (1 + nom)) ** k for k in range(n))
        return capital / f

    def lasts(capital, y, limit=60):          # years the capital lasts at the planned withdrawals
        c, n = capital, 0
        while n < limit:
            w = gap0 * (1 + infl) ** (y + n + 1 - start)
            if c < w:
                return n + (c / w if w > 0 else 0)
            c = (c - w) * (1 + nom)
            n += 1
        return limit

    # ------------------------------------------------------------- capital snapshots
    cdf = read_sheet(path, "Capital", ["Year", "Holding", "Bucket", "Value_CHF"])
    holdings = defaultdict(list)
    for _, r in cdf.iterrows():
        if blank(r["Year"]) or blank(r["Value_CHF"]):
            continue
        b = str(r["Bucket"]).strip().capitalize() if not blank(r["Bucket"]) else "Growth"
        if b not in ("Cash", "Bonds", "Growth"):
            raise SheetError(f"{path.name}, Capital: Bucket must be Cash, Bonds or Growth (found '{r['Bucket']}')")
        holdings[int(num(r["Year"]))].append({
            "account": "" if blank(r.get("Account")) else str(r.get("Account")),
            "holding": str(r["Holding"]), "isin": "" if blank(r.get("ISIN")) else str(r.get("ISIN")),
            "bucket": b, "value": num(r["Value_CHF"]),
            "cost": None if blank(r.get("Cost_Basis_CHF")) else num(r.get("Cost_Basis_CHF"))})
    if start not in holdings:
        raise SheetError(f"{path.name}, Capital: no lines for the start year {start}")
    actual = {y: sum(h["value"] for h in hs) for y, hs in holdings.items()}
    latest = max(y for y in holdings if y <= end)

    # ------------------------------------------------------------- flows (with the expense link)
    flows = {}
    fdf = read_sheet(path, "Flows", ["Year"])
    for _, r in fdf.iterrows():
        if blank(r["Year"]):
            continue
        y = int(num(r["Year"]))
        inc = None if blank(r.get("Income_Received")) else num(r.get("Income_Received"))
        spend = None if blank(r.get("Spending_Actual")) else num(r.get("Spending_Actual"))
        source = "spreadsheet"
        if spend is None and y in expenses_by_year:
            e = expenses_by_year[y]
            spend = e["total"]["forecast_year"]
            source = "expense tracker" + ("" if e["closed_through"] == 12 else f" (forecast, actual to {e['closed_name']})")
        wd = None if blank(r.get("Withdrawn_From_Capital")) else num(r.get("Withdrawn_From_Capital"))
        if wd is None and spend is not None and inc is not None:
            wd = spend - inc
        flows[y] = {"year": y, "income": inc, "spending": spend, "spending_source": source if spend is not None else None,
                    "withdrawn": wd, "planned_withdrawal": planned_w(y),
                    "note": "" if blank(r.get("Note")) else str(r.get("Note"))}

    # ------------------------------------------------------------- yearly verdicts
    years = []
    for y in sorted(actual):
        if y < start or y > end:
            continue
        req = required(y)
        a = actual[y]
        nxt = planned_w(y + 1)
        sus = sustainable(a, y)
        years.append({"year": y, "capital": a, "required": req, "surplus": a - req, "on_track": a >= req - 0.5,
                      "planned_next": nxt, "sustainable_next": sus, "adjust_next": sus - nxt,
                      "lasts_years": lasts(a, y), "remaining_years": end - y,
                      "withdrawn": flows.get(y, {}).get("withdrawn"), "planned_withdrawal": planned_w(y)})

    # ------------------------------------------------------------- paths for the chart
    plan_path, req_path, proj_path = [], [], []
    p = actual[start]
    for y in range(start, end + 1):
        if y > start:
            p = (p - planned_w(y)) * (1 + nom)
        plan_path.append({"year": y, "value": max(p, 0)})
        req_path.append({"year": y, "value": required(y)})
    c = actual[latest]
    for y in range(latest, end + 1):
        if y > latest:
            c = (c - planned_w(y)) * (1 + nom)
        proj_path.append({"year": y, "value": max(c, 0)})
    end_today = proj_path[-1]["value"] / (1 + infl) ** (end - start)

    # ------------------------------------------------------------- buckets and the refill suggestion
    hs = holdings[latest]
    bucket = {b: sum(h["value"] for h in hs if h["bucket"] == b) for b in ("Cash", "Bonds", "Growth")}
    w_next = planned_w(latest + 1)
    target = {"Cash": s["Cash_Years"] * w_next, "Bonds": s["Bond_Years"] * w_next}
    target["Growth"] = max(actual[latest] - target["Cash"] - target["Bonds"], 0)

    sales = _sales(path, s)
    prev = max([y for y in holdings if y < latest], default=None)
    growth_change = None
    if prev is not None:
        g_prev = sum(h["value"] for h in holdings[prev] if h["bucket"] == "Growth")
        g_sold = sum(x["proceeds"] for x in sales if x["year"] == latest and x["bucket"] == "Growth")
        if g_prev > 0:
            growth_change = (bucket["Growth"] + g_sold) / g_prev - 1
    g_start = sum(h["value"] for h in holdings[start] if h["bucket"] == "Growth")
    refill = _refill(bucket, target, growth_change, bucket["Growth"] >= g_start, s["Safety_Floor_Years"] * w_next)

    # ------------------------------------------------------------- private-investor checks per year
    checks = []
    gains_limit = s["Gains_Limit_pct"] / 100 * s["Net_Taxable_Income"]
    for y in sorted({x["year"] for x in sales}):
        sy = [x for x in sales if x["year"] == y]
        gains = sum(x["gain"] for x in sy if x["gain"] is not None)
        proceeds = sum(x["proceeds"] for x in sy)
        base = actual.get(y - 1)
        short = [x for x in sy if x["held_ok"] is False]
        checks.append({"year": y, "sales": len(sy), "gains": gains, "gains_limit": gains_limit,
                       "gains_ok": gains_limit <= 0 or gains <= gains_limit,
                       "turnover": 2 * proceeds, "turnover_limit": s["Turnover_Multiple"] * base if base else None,
                       "turnover_ok": (2 * proceeds <= s["Turnover_Multiple"] * base) if base else None,
                       "short_holdings": len(short), "holding_ok": not short})

    last = years[-1] if years else None
    return {
        "file": path.name, "settings": s, "nominal_return_pct": nom * 100, "gap_today": gap0,
        "start_year": start, "end_year": end, "latest_year": latest, "years": years, "flows": list(flows.values()),
        "plan_path": plan_path, "required_path": req_path, "projection": proj_path,
        "actual_path": [{"year": y, "value": actual[y]} for y in sorted(actual) if start <= y <= end],
        "end_value_projected": proj_path[-1]["value"], "end_value_today": end_today,
        "holdings": hs, "buckets": bucket, "bucket_targets": target, "growth_change": growth_change,
        "refill": refill, "sales": sales, "checks": checks,
        "status": None if not last else {"year": last["year"], "on_track": last["on_track"],
                                         "surplus": last["surplus"], "adjust_next": last["adjust_next"],
                                         "lasts_years": last["lasts_years"]},
    }


def _sales(path, s):
    try:
        df = read_sheet(path, "Sales", ["Sale_Date", "Holding", "Proceeds_CHF"])
    except SheetError as e:
        if "missing" in str(e) and "Sales" in str(e):
            return []
        raise
    out = []
    min_days = s["Min_Holding_Months"] * 30.44
    for _, r in df.iterrows():
        d = to_date(r["Sale_Date"])
        if d is None:
            continue
        bought = to_date(r.get("Purchase_Date"))
        proceeds = num(r["Proceeds_CHF"])
        cost = None if blank(r.get("Cost_CHF")) else num(r.get("Cost_CHF"))
        days = (d - bought).days if bought else None
        out.append({"date": d, "year": d.year, "holding": str(r["Holding"]),
                    "isin": "" if blank(r.get("ISIN")) else str(r.get("ISIN")),
                    "bucket": "Growth" if blank(r.get("Bucket")) else str(r.get("Bucket")).strip().capitalize(),
                    "purchase_date": bought, "held_days": days, "held_ok": None if days is None else days >= min_days,
                    "proceeds": proceeds, "cost": cost, "gain": None if cost is None else proceeds - cost,
                    "note": "" if blank(r.get("Note")) else str(r.get("Note"))})
    return out


def _refill(bucket, target, growth_change, growth_recovered, floor):
    """The yearly refill: cash first; from shares after a good year, from bonds after a bad one;
    bonds back to target in full once shares have recovered, otherwise half the gap."""
    steps = []
    need_cash = max(target["Cash"] - bucket["Cash"], 0)
    bond_gap = max(target["Bonds"] - bucket["Bonds"], 0)
    good_year = growth_change is None or growth_change >= 0
    if need_cash > 0:
        if good_year:
            steps.append({"sell": "Growth", "amount": need_cash, "to": "Cash", "why": "shares had a good year: refill cash from shares"})
        else:
            from_bonds = min(need_cash, bucket["Bonds"])
            steps.append({"sell": "Bonds", "amount": from_bonds, "to": "Cash", "why": "shares fell: refill cash from bonds, leave shares to recover"})
            if from_bonds < need_cash:
                steps.append({"sell": "Growth", "amount": need_cash - from_bonds, "to": "Cash", "why": "bonds are not enough: the rest from shares"})
            bond_gap += from_bonds
    if good_year and bond_gap > 0:
        part = bond_gap if growth_recovered else bond_gap / 2
        steps.append({"sell": "Growth", "amount": part, "to": "Bonds",
                      "why": "refill the bond reserve in full: shares are above their starting value" if growth_recovered
                      else "refill half the bond gap: shares are still below their starting value"})
    after_safe = bucket["Cash"] + bucket["Bonds"] + sum(x["amount"] for x in steps if x["sell"] == "Growth")
    return {"steps": steps, "need_cash": need_cash, "bond_gap": max(target["Bonds"] - bucket["Bonds"], 0),
            "good_year": good_year, "safety_floor": floor, "floor_ok": after_safe >= floor,
            "total_sell": sum(x["amount"] for x in steps)}
