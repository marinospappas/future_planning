"""
Pension and investment tracking: is the capital on track to last the planned number of years?

Input: data/<env>/pension/pension_plan.xlsx with these sheets
    Settings  Setting | Value
              Plan_Start_Year      the year whose year-end values are the starting point
              Horizon_Years        how many years the money must last (e.g. 30)
              Annual_Spending_Plan planned spending per year incl. taxes, in today's francs
              Annual_Income        other regular income per year in today's francs (on top of the
                                   Pensions sheet; usually 0)
              Real_Return_pct      expected return after inflation and fund costs (e.g. 2.5)
              Inflation_pct        expected inflation (e.g. 1)
              Plan_EUR_CHF, Plan_GBP_CHF  exchange rates for the pensions in the plan; blank = the
                                   12-month average from the markets project's rates file
              Cash_Years, Bond_Years, Safety_Floor_Years   bucket sizes in years of withdrawals
              Gold_pct, Gold_Band_pct  gold bucket: target share of the capital, and how far (in % of
                                   that target) it may drift before it is rebalanced (0 = no gold)
              Net_Taxable_Income, Gains_Limit_pct          realized gains limit (private investor)
              Min_Holding_Months, Turnover_Multiple        the other private-investor checks
    Pensions  Pension | Currency | Annual_Amount | Start_Date | End_Date | Inflation_Linked | Note
              one line per pension, NAMED as you like; amounts in today's money of that currency.
              Inflation_Linked = Yes: the amount rises with inflation; No: stays the same.
    Pots      Pot | Country | Role | Locked_Until | Note
              one line per capital pot, NAMED as you like. Role:
                Managed   - used for the withdrawals and the yearly refill
                Hold      - counted in the capital and the buckets, but left as it is (never sold)
              Locked_Until (optional): the pot cannot be sold before this date; from then on it
              follows its Role.
    Capital   Year | Pot | Account | Holding | ISIN | Bucket | Value_CHF | Currency | Value | Cost_Basis_CHF
              one line per holding at each year end; Pot = a name from the Pots sheet;
              Bucket is Cash, Bonds, Gold or Growth. Give Value_CHF, or Value + Currency (EUR/GBP,
              converted at the year-end rate).
    Flows     Year | Income_Received | Spending_Actual | Withdrawn_From_Capital | Note
              Spending_Actual left blank -> taken from that year's expense tracker
              Withdrawn_From_Capital left blank -> Spending_Actual - Income_Received
    Sales     Sale_Date | Pot | Holding | ISIN | Bucket | Purchase_Date | Proceeds_CHF | Cost_CHF | Note

Older workbooks without Pensions or Pots still work: Annual_Income is then the only income, and
every holding is in one managed pot.

The verdict each year: the capital at year end against the capital REQUIRED to pay the planned
withdrawals (spending minus the pensions of each year) for the remaining years, at the expected
return. Above = on track (surplus), below = not on track (deficit), with the spending that would be
sustainable from now on.
"""
import datetime as dt
from collections import defaultdict

from common import fx
from common.sheets import SheetError, blank, num, read_settings, read_sheet, to_date

BUCKETS = ("Cash", "Bonds", "Gold", "Growth")
DEFAULTS = {"Horizon_Years": 30, "Annual_Income": 0, "Annual_Spending_Plan": 0, "Real_Return_pct": 2.5,
            "Inflation_pct": 1, "Cash_Years": 2, "Bond_Years": 5, "Safety_Floor_Years": 3,
            "Gold_pct": 0, "Gold_Band_pct": 20,
            "Net_Taxable_Income": 0, "Gains_Limit_pct": 50, "Min_Holding_Months": 6, "Turnover_Multiple": 5}
FALLBACK_FX = {"CHF": 1.0, "EUR": 0.95, "GBP": 1.10}
MAIN_POT = "(no pot given)"


def _settings(path):
    raw = read_settings(path)
    s = {k: num(raw.get(k), v) for k, v in DEFAULTS.items()}
    s["Plan_Start_Year"] = int(num(raw.get("Plan_Start_Year"), 0))
    if not s["Plan_Start_Year"]:
        raise SheetError(f"{path.name}, Settings: Plan_Start_Year is missing")
    s["_fx_raw"] = {"EUR": raw.get("Plan_EUR_CHF"), "GBP": raw.get("Plan_GBP_CHF")}
    return s


def _optional(path, sheet, required):
    """A sheet that older workbooks do not have: None if it is missing."""
    try:
        return read_sheet(path, sheet, required)
    except SheetError as e:
        if f"the sheet '{sheet}' is missing" in str(e):
            return None
        raise


def _yes(x, default=True):
    if blank(x):
        return default
    return str(x).strip().lower() in ("yes", "y", "ja", "true", "1", "x")


def _plan_fx(s):
    """Exchange rates (CHF per unit) for the pensions in the plan."""
    out, src = {"CHF": 1.0}, {}
    for c in ("EUR", "GBP"):
        v = s["_fx_raw"].get(c)
        if not blank(v) and num(v, 0) > 0:
            out[c], src[c] = num(v), "Settings"
        else:
            a = fx.average_rate(c)
            out[c], src[c] = (a, "12-month average") if a else (FALLBACK_FX[c], "fallback")
    return out, src


def _pensions(path, s, plan_fx):
    df = _optional(path, "Pensions", ["Pension", "Currency", "Annual_Amount"])
    out = []
    if df is not None:
        for _, r in df.iterrows():
            if blank(r["Pension"]):
                continue
            ccy = "CHF" if blank(r["Currency"]) else str(r["Currency"]).strip().upper()
            if ccy not in plan_fx:
                raise SheetError(f"{path.name}, Pensions: Currency must be CHF, EUR or GBP (found '{r['Currency']}')")
            out.append({"name": str(r["Pension"]).strip(), "currency": ccy,
                        "amount": num(r["Annual_Amount"], 0),
                        "start": to_date(r.get("Start_Date")), "end": to_date(r.get("End_Date")),
                        "linked": _yes(r.get("Inflation_Linked")),
                        "note": "" if blank(r.get("Note")) else str(r.get("Note"))})
    if s["Annual_Income"]:
        out.append({"name": "Other income (Settings)", "currency": "CHF", "amount": s["Annual_Income"],
                    "start": None, "end": None, "linked": True, "note": "Annual_Income in Settings"})
    for p in out:
        p["chf_today"] = p["amount"] * plan_fx[p["currency"]]
    return out


def _share_of_year(p, y):
    """Part of year y in which the pension is paid (by month)."""
    first = dt.date(y, 1, 1) if p["start"] is None or p["start"] < dt.date(y, 1, 1) else p["start"]
    last = dt.date(y, 12, 31) if p["end"] is None or p["end"] > dt.date(y, 12, 31) else p["end"]
    if first.year != y or last < first:
        return 0.0
    return (last.month - first.month + 1) / 12


def _pots(path, names_in_capital):
    df = _optional(path, "Pots", ["Pot"])
    pots = {}
    if df is not None:
        for _, r in df.iterrows():
            if blank(r["Pot"]):
                continue
            name = str(r["Pot"]).strip()
            role = "Managed" if blank(r.get("Role")) else str(r.get("Role")).strip().capitalize()
            if role not in ("Managed", "Hold"):
                raise SheetError(f"{path.name}, Pots: Role must be Managed or Hold (found '{r.get('Role')}' for {name})")
            pots[name] = {"name": name, "country": "" if blank(r.get("Country")) else str(r.get("Country")).strip(),
                          "role": role, "locked_until": to_date(r.get("Locked_Until")),
                          "note": "" if blank(r.get("Note")) else str(r.get("Note"))}
    unknown = [n for n in names_in_capital if n not in pots]
    if pots and unknown and unknown != [MAIN_POT]:
        raise SheetError(f"{path.name}, Capital: pot(s) {', '.join(unknown)} are not in the Pots sheet "
                         f"(defined: {', '.join(pots)})")
    for n in names_in_capital:                       # older workbooks: one managed pot
        pots.setdefault(n, {"name": n, "country": "", "role": "Managed", "locked_until": None, "note": ""})
    return pots


def load(path, expenses_by_year=None):
    s = _settings(path)
    expenses_by_year = expenses_by_year or {}
    start, horizon = s["Plan_Start_Year"], int(s["Horizon_Years"])
    end = start + horizon
    infl, real = s["Inflation_pct"] / 100, s["Real_Return_pct"] / 100
    nom = (1 + real) * (1 + infl) - 1
    plan_fx, plan_fx_src = _plan_fx(s)
    pensions = _pensions(path, s, plan_fx)

    def income(y):                            # planned pension income in year y, in that year's francs
        tot = 0.0
        for p in pensions:
            f = _share_of_year(p, y)
            if f:
                tot += p["chf_today"] * f * ((1 + infl) ** (y - start) if p["linked"] else 1.0)
        return tot

    def spending(y):
        return s["Annual_Spending_Plan"] * (1 + infl) ** (y - start)

    def w_raw(y):                             # spending minus pensions in year y (negative = surplus income)
        return spending(y) - income(y)

    def planned_w(y):                         # planned withdrawal in year y, in that year's francs
        return w_raw(y) if start < y <= end else 0.0

    def required(y):                          # capital needed at the end of year y
        return sum(planned_w(y + k) / (1 + nom) ** (k - 1) for k in range(1, end - y + 1))

    def sustainable_spend(capital, y):        # yearly spending (today's francs) the capital supports to the end
        n = end - y
        if n <= 0:
            return None
        a = sum((1 + infl) ** (y + k - start) / (1 + nom) ** (k - 1) for k in range(1, n + 1))
        b = sum(income(y + k) / (1 + nom) ** (k - 1) for k in range(1, n + 1))
        return (capital + b) / a

    def lasts(capital, y, limit=60):          # years the capital lasts at the planned spending
        c, n = capital, 0
        while n < limit:
            w = w_raw(y + n + 1)
            if c < w:
                return n + (c / w if w > 0 else 0)
            c = (c - w) * (1 + nom)
            n += 1
        return limit

    def span(y0, years):                      # planned withdrawals of the next `years` years after y0
        tot, k = 0.0, 1
        while years > 0:
            part = min(1.0, years)
            tot += max(w_raw(y0 + k), 0) * part
            years -= part
            k += 1
        return tot

    # ------------------------------------------------------------- capital snapshots
    cdf = read_sheet(path, "Capital", ["Year", "Holding", "Bucket"])
    conv = fx.Converter({c: v for c, v in plan_fx.items() if c != "CHF"})
    holdings = defaultdict(list)
    for _, r in cdf.iterrows():
        if blank(r["Year"]):
            continue
        y = int(num(r["Year"]))
        if not blank(r.get("Value_CHF")):
            value, ccy, local = num(r.get("Value_CHF")), "CHF", None
        elif not blank(r.get("Value")):
            ccy = "CHF" if blank(r.get("Currency")) else str(r.get("Currency")).strip().upper()
            local = num(r.get("Value"))
            if ccy == "CHF":
                value = local
            elif ccy in ("EUR", "GBP"):
                value = conv.chf(local, ccy, dt.date(y, 12, 31))
            else:
                raise SheetError(f"{path.name}, Capital: Currency must be CHF, EUR or GBP (found '{r.get('Currency')}')")
        else:
            continue
        b = str(r["Bucket"]).strip().capitalize() if not blank(r["Bucket"]) else "Growth"
        if b not in BUCKETS:
            raise SheetError(f"{path.name}, Capital: Bucket must be Cash, Bonds, Gold or Growth (found '{r['Bucket']}')")
        holdings[y].append({
            "pot": MAIN_POT if blank(r.get("Pot")) else str(r.get("Pot")).strip(),
            "account": "" if blank(r.get("Account")) else str(r.get("Account")),
            "holding": str(r["Holding"]), "isin": "" if blank(r.get("ISIN")) else str(r.get("ISIN")),
            "bucket": b, "value": value, "currency": ccy, "local_value": local,
            "cost": None if blank(r.get("Cost_Basis_CHF")) else num(r.get("Cost_Basis_CHF"))})
    if start not in holdings:
        raise SheetError(f"{path.name}, Capital: no lines for the start year {start}")
    pots = _pots(path, sorted({h["pot"] for hs in holdings.values() for h in hs}))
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
        flows[y] = {"year": y, "income": inc, "income_planned": income(y), "spending": spend,
                    "spending_source": source if spend is not None else None,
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
        ss = sustainable_spend(a, y)
        sus = ss * (1 + infl) ** (y + 1 - start) - income(y + 1) if ss is not None else a
        years.append({"year": y, "capital": a, "required": req, "surplus": a - req, "on_track": a >= req - 0.5,
                      "planned_next": nxt, "sustainable_next": sus, "adjust_next": sus - nxt,
                      "sustainable_spend_today": ss,
                      "lasts_years": lasts(a, y), "remaining_years": end - y,
                      "withdrawn": flows.get(y, {}).get("withdrawn"), "planned_withdrawal": planned_w(y)})

    # ------------------------------------------------------------- paths for the charts
    plan_path, req_path, proj_path, cash_plan = [], [], [], []
    p = actual[start]
    for y in range(start, end + 1):
        if y > start:
            p = (p - planned_w(y)) * (1 + nom)
        plan_path.append({"year": y, "value": max(p, 0)})
        req_path.append({"year": y, "value": required(y)})
        if y > start:
            per = {pn["name"]: pn["chf_today"] * _share_of_year(pn, y) * ((1 + infl) ** (y - start) if pn["linked"] else 1.0)
                   for pn in pensions}
            cash_plan.append({"year": y, "spending": spending(y), "income": income(y), "withdrawal": planned_w(y),
                              "by_pension": per})
    c = actual[latest]
    for y in range(latest, end + 1):
        if y > latest:
            c = (c - planned_w(y)) * (1 + nom)
        proj_path.append({"year": y, "value": max(c, 0)})
    end_today = proj_path[-1]["value"] / (1 + infl) ** (end - start)

    # ------------------------------------------------------------- pots at the latest year end
    hs = holdings[latest]
    decision = dt.date(latest + 1, 1, 15)            # the refill is done in January
    pot_rows = []
    for name, pt in pots.items():
        ph = [h for h in hs if h["pot"] == name]
        locked = pt["locked_until"] is not None and pt["locked_until"] > decision
        sellable = pt["role"] == "Managed" and not locked
        pot_rows.append({**pt, "locked": locked, "sellable": sellable,
                         "value": sum(h["value"] for h in ph),
                         "buckets": {b: sum(h["value"] for h in ph if h["bucket"] == b) for b in BUCKETS},
                         "start_value": sum(h["value"] for h in holdings[start] if h["pot"] == name)})
    sellable_pots = {r["name"] for r in pot_rows if r["sellable"]}

    # ------------------------------------------------------------- buckets and the refill suggestion
    bucket = {b: sum(h["value"] for h in hs if h["bucket"] == b) for b in BUCKETS}
    can_sell = {b: sum(h["value"] for h in hs if h["bucket"] == b and h["pot"] in sellable_pots) for b in BUCKETS}
    target = {"Cash": span(latest, s["Cash_Years"]),
              "Bonds": span(latest + int(s["Cash_Years"]), s["Bond_Years"]),
              "Gold": s["Gold_pct"] / 100 * actual[latest]}
    target["Growth"] = max(actual[latest] - target["Cash"] - target["Bonds"] - target["Gold"], 0)

    sales = _sales(path, s)
    prev = max([y for y in holdings if y < latest], default=None)
    growth_change = None
    if prev is not None:
        g_prev = sum(h["value"] for h in holdings[prev] if h["bucket"] == "Growth")
        g_sold = sum(x["proceeds"] for x in sales if x["year"] == latest and x["bucket"] == "Growth")
        if g_prev > 0:
            growth_change = (bucket["Growth"] + g_sold) / g_prev - 1
    g_start = sum(h["value"] for h in holdings[start] if h["bucket"] == "Growth")
    gold_prev = sum(h["value"] for h in holdings[prev] if h["bucket"] == "Gold") if prev is not None else 0
    gold_sold = sum(x["proceeds"] for x in sales if x["year"] == latest and x["bucket"] == "Gold")
    gold_change = (bucket["Gold"] + gold_sold) / gold_prev - 1 if gold_prev > 0 else None
    refill = _refill(bucket, target, growth_change, bucket["Growth"] >= g_start, span(latest, s["Safety_Floor_Years"]),
                     s["Gold_Band_pct"] / 100, can_sell)
    refill["from_pots"] = sorted(sellable_pots)
    refill["plan"] = _action_plan(refill, hs, sellable_pots, bucket, target, s, latest,
                                  planned_w(latest + 1), growth_change, gold_change)
    refill["not_sold"] = [{"name": r["name"], "why": f"locked until {r['locked_until']:%d.%m.%Y}" if r["locked"]
                           else "left as is"} for r in pot_rows if not r["sellable"]]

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
    settings = {k: v for k, v in s.items() if not k.startswith("_")}
    return {
        "file": path.name, "settings": settings, "nominal_return_pct": nom * 100,
        "gap_today": s["Annual_Spending_Plan"] - income(start + 1) / (1 + infl),
        "start_year": start, "end_year": end, "latest_year": latest, "years": years, "flows": list(flows.values()),
        "plan_path": plan_path, "required_path": req_path, "projection": proj_path, "cash_plan": cash_plan,
        "actual_path": [{"year": y, "value": actual[y]} for y in sorted(actual) if start <= y <= end],
        "end_value_projected": proj_path[-1]["value"], "end_value_today": end_today,
        "pensions": pensions, "plan_fx": plan_fx, "plan_fx_source": plan_fx_src,
        "pots": pot_rows, "holdings": hs, "buckets": bucket, "bucket_targets": target, "can_sell": can_sell,
        "growth_change": growth_change, "gold_change": gold_change,
        "refill": refill, "sales": sales, "checks": checks,
        "status": None if not last else {"year": last["year"], "on_track": last["on_track"],
                                         "surplus": last["surplus"], "adjust_next": last["adjust_next"],
                                         "lasts_years": last["lasts_years"],
                                         "sustainable_spend_today": last["sustainable_spend_today"]},
    }


def _sales(path, s):
    df = _optional(path, "Sales", ["Sale_Date", "Holding", "Proceeds_CHF"])
    if df is None:
        return []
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
                    "pot": "" if blank(r.get("Pot")) else str(r.get("Pot")),
                    "isin": "" if blank(r.get("ISIN")) else str(r.get("ISIN")),
                    "bucket": "Growth" if blank(r.get("Bucket")) else str(r.get("Bucket")).strip().capitalize(),
                    "purchase_date": bought, "held_days": days, "held_ok": None if days is None else days >= min_days,
                    "proceeds": proceeds, "cost": cost, "gain": None if cost is None else proceeds - cost,
                    "note": "" if blank(r.get("Note")) else str(r.get("Note"))})
    return out


def _refill(bucket, target, growth_change, growth_recovered, floor, band=0.2, can_sell=None):
    """The yearly refill. Targets count every pot; only the managed, unlocked pots are sold from
    (can_sell = what they hold per bucket); what is bought goes into those pots.
    1. Cash back to target: first from gold above its target band, then from shares after a good
       year, or from bonds (then shares) after a bad one, leaving the shares to recover.
    2. Bonds back to target: from gold above its band, then from shares in a good year - in full
       once shares are above their starting value, otherwise half the gap.
    3. Gold back to target (only after a good year for shares, and only beyond the band): from
       shares if it is too low; any gold still above the band goes into shares."""
    steps = []
    left = dict(bucket)                       # what is left in each bucket as the steps are planned
    free = dict(can_sell if can_sell is not None else bucket)
    good_year = growth_change is None or growth_change >= 0
    gold_hi = target["Gold"] * (1 + band) if target["Gold"] > 0 else 0.0
    gold_lo = target["Gold"] * (1 - band)

    def gold_spare():                         # gold that may be sold: above the band, down to target
        return max(left["Gold"] - target["Gold"], 0) if left["Gold"] > gold_hi else 0.0

    def sell(src, amount, to, why):
        amount = min(amount, left[src], free[src])
        if amount < 1:
            return 0.0
        left[src] -= amount
        free[src] -= amount
        left[to] += amount
        free[to] += amount
        steps.append({"sell": src, "amount": amount, "to": to, "why": why})
        return amount

    need_cash = max(target["Cash"] - bucket["Cash"], 0)
    bond_gap0 = max(target["Bonds"] - bucket["Bonds"], 0)
    gold_spare0 = gold_spare()
    if need_cash > 0:
        n = need_cash - sell("Gold", min(need_cash, gold_spare()), "Cash", "gold is above its target: refill cash from gold first")
        if n > 0:
            if good_year:
                n -= sell("Growth", n, "Cash", "shares had a good year: refill cash from shares")
            else:
                n -= sell("Bonds", n, "Cash", "shares fell: refill cash from bonds, leave shares to recover")
                if n > 0:
                    n -= sell("Growth", n, "Cash", "bonds are not enough: the rest from shares")
            if n > 0 and good_year:
                n -= sell("Bonds", n, "Cash", "not enough shares in the managed pots: the rest from bonds")
    gap = max(target["Bonds"] - left["Bonds"], 0)
    if gap > 0:
        gap -= sell("Gold", min(gap, gold_spare()), "Bonds", "gold is above its target: refill the bond reserve from gold")
        if good_year and gap > 0:
            part = gap if growth_recovered else gap / 2
            sell("Growth", part, "Bonds", "refill the bond reserve in full: shares are above their starting value" if growth_recovered
                 else "refill half the bond gap: shares are still below their starting value")
    if good_year and target["Gold"] > 0:
        if left["Gold"] < gold_lo:
            sell("Growth", target["Gold"] - left["Gold"], "Gold", "gold is below its target band: top it up from shares")
        elif gold_spare() > 0:
            sell("Gold", gold_spare(), "Growth", "gold is still above its target band: move the rest into shares")
    after_safe = left["Cash"] + left["Bonds"]
    short = max(target["Cash"] - left["Cash"], 0)
    return {"steps": steps, "need_cash": need_cash, "bond_gap": bond_gap0, "gold_spare": gold_spare0,
            "gold_band": [gold_lo, gold_hi], "good_year": good_year, "safety_floor": floor,
            "floor_ok": after_safe >= floor, "total_sell": sum(x["amount"] for x in steps), "after": left,
            "cash_still_short": short}


def _action_plan(refill, hs, sellable, bucket, target, s, latest, w_next, growth_change, gold_change):
    """The refill turned into trades per holding in the managed (sellable) pots, with the targets.
    Sells and buys are spread over the holdings of a bucket in proportion to their value."""
    managed = [dict(h) for h in hs if h["pot"] in sellable]
    for h in managed:
        h["after"] = h["value"]
    trades = []

    def pick(b):
        return [h for h in managed if h["bucket"] == b]

    def spread(b, amount, sign, step, why):
        hold = pick(b)
        if not hold:                              # nothing of this kind yet: a new holding is needed
            h = {"pot": sorted(sellable)[0] if sellable else "", "holding": f"New {b.lower()} holding", "isin": "",
                 "account": "", "bucket": b, "value": 0.0, "after": 0.0, "cost": None, "new": True}
            managed.append(h)
            hold = [h]
        if b == "Cash":                           # cash goes into / comes out of the largest account
            hold = [max(hold, key=lambda h: h["after"])]
        tot = sum(max(h["after"], 0) for h in hold)
        for h in hold:
            part = amount * (max(h["after"], 0) / tot if tot > 0 else 1 / len(hold))
            if part < 1:
                continue
            h["after"] += sign * part
            gain = None
            if sign < 0 and h.get("cost") is not None and h["value"] > 0 and b != "Cash":
                gain = part * (1 - h["cost"] / h["value"])
            trades.append({"step": step, "action": "Sell" if sign < 0 else "Buy", "pot": h["pot"],
                           "holding": h["holding"], "isin": h.get("isin", ""), "bucket": b,
                           "amount": part, "gain": gain, "why": why})

    for i, st in enumerate(refill["steps"], 1):
        spread(st["sell"], st["amount"], -1, i, st["why"])
        spread(st["to"], st["amount"], +1, i, st["why"])

    rows = []
    for b in BUCKETS:
        others = sum(h["value"] for h in hs if h["bucket"] == b and h["pot"] not in sellable)
        now = sum(h["value"] for h in managed if h["bucket"] == b)
        after = sum(h["after"] for h in managed if h["bucket"] == b)
        m_target = max(target[b] - others, 0)
        rows.append({"bucket": b, "target": target[b], "all_now": bucket[b], "all_after": others + after,
                     "others": others, "managed_target": m_target, "managed_now": now, "managed_after": after,
                     "gap_after": others + after - target[b]})
    sells = [t for t in trades if t["action"] == "Sell"]
    gains = [t["gain"] for t in sells if t["gain"] is not None]
    safe_years = s["Cash_Years"] + s["Bond_Years"]
    return {"year": latest + 1, "withdrawal_next": w_next, "safe_years": safe_years,
            "safe_target": target["Cash"] + target["Bonds"], "safe_now": bucket["Cash"] + bucket["Bonds"],
            "growth_change": growth_change, "gold_change": gold_change, "good_year": refill["good_year"],
            "rows": rows, "trades": trades, "holdings": managed,
            "sell_total": sum(t["amount"] for t in sells), "gain_estimate": sum(gains) if gains else None,
            "pots": sorted(sellable)}
