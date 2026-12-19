"""
Pension and investment tracking: is the capital on track to last the planned number of years?

Input: data/<env>/pension/pension_plan.xlsx with these sheets
    Settings  Setting | Value
              Plan_Start_Date      the day the plan starts (e.g. 01.01.2027): its first year of withdrawals;
                                   the starting capital is the 31 December values of the year before
              Plan_Start_Year      older workbooks: the year whose year-end values are the starting point
                                   (used only without Plan_Start_Date)
              Plan_End_Date        the date the money must last until (e.g. 31.12.2056); the plan runs to the
                                   end of that year and counts the years left from today
              Horizon_Years        older workbooks: how many years after Plan_Start_Year (used only without
                                   Plan_End_Date)
              Annual_Spending_Plan planned spending per year incl. taxes, in today's francs
              Annual_Income        other regular income per year in today's francs (on top of the
                                   Pensions sheet; usually 0)
              Real_Return_pct      expected return of the GROWTH bucket after inflation and fund costs
                                   (e.g. 4); only the Growth holdings earn it
              Safe_Return_pct      optional: return a year of cash, bonds and gold before inflation
                                   (blank = 0: they earn nothing)
              Inflation_pct        expected inflation (e.g. 1)
              Plan_EUR_CHF, Plan_GBP_CHF  exchange rates for the pensions in the plan; blank = the
                                   12-month average from the markets project's rates file
              Cash_Years, Bond_Years, Safety_Floor_Years   bucket sizes in years of withdrawals
              Gold_pct, Gold_Band_pct  gold bucket: target share of the capital, and how far (in % of
                                   that target) it may drift before it is rebalanced (0 = no gold)
              Net_Taxable_Income, Gains_Limit_pct          realized gains limit (private investor); without
                                   Net_Taxable_Income: 90% of the planned pensions of each year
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
from pathlib import Path
import datetime as dt
from collections import defaultdict

from common import fx
from common.sheets import SheetError, blank, num, read_settings, read_sheet, to_date

BUCKETS = ("Cash", "Bonds", "Gold", "Growth")
DEFAULTS = {"Horizon_Years": 30, "Annual_Income": 0, "Annual_Spending_Plan": 0, "Real_Return_pct": 2.5, "Safe_Return_pct": 0,
            "Inflation_pct": 1, "Cash_Years": 2, "Bond_Years": 5, "Safety_Floor_Years": 3,
            "Gold_pct": 0, "Gold_Band_pct": 20,
            "Net_Taxable_Income": 0, "Gains_Limit_pct": 50, "Min_Holding_Months": 6, "Turnover_Multiple": 5}
FALLBACK_FX = {"CHF": 1.0, "EUR": 0.95, "GBP": 1.10}
MANAGED_POT = "Swiss Portfolio"
NET_OF_PENSIONS = 0.9      # Net_Taxable_Income not given: this share of the pensions (pensions less deductions)
# Tax on capital payouts from pension savings (2nd pillar, pillar 3a), canton Solothurn: the canton's
# withholding-tax tariff for capital payouts, which includes the federal tax (Quellensteuertarife,
# BGS 614.159.031, valid from 1.1.2021). Residents are taxed at 1/4 of the ordinary cantonal tariff
# times the canton/commune/church multipliers plus 1/5 of the federal tariff; this table is a close
# estimate of that total. For the exact figure use the tax office's calculator and Capital_Tax_pct.
CAPITAL_TAX = {  # marginal brackets (width CHF, rate %); from 750'000 the tax is 8.6% of the whole amount
    "Married": [(20000, 0.0), (5000, 1.5), (25000, 4.5), (25000, 6.0), (25000, 6.5), (25000, 7.8),
                (25000, 8.5), (625000, 9.3)],
    "Single": [(20000, 1.5), (5000, 4.5), (25000, 6.0), (25000, 6.5), (25000, 7.5), (25000, 8.5),
               (25000, 9.0), (150000, 9.5), (450000, 8.9)],
}
MAIN_POT = "(no pot given)"
EDITABLE_SETTINGS = {"Real_Return_pct": (-5.0, 15.0),   # can be changed with + / - on the dashboard (allowed range)
                     "Plan_End_Date": "date", "Plan_Start_Date": "date"}


def save_setting(path, name, value):
    """Write one Settings value into the workbook (the + / - buttons' Save). Only that one cell is
    changed, directly in the file: every other cell, formula and stored result stays exactly as it
    was (saving the whole workbook with openpyxl would drop the stored results of all formulas).
    Keeps a copy of the file as it was: <name>.before_last_save.xlsx."""
    import html, re, shutil, tempfile, zipfile
    if name not in EDITABLE_SETTINGS:
        raise ValueError(f"{name} cannot be changed from the dashboard")
    if EDITABLE_SETTINGS[name] == "date":
        d = to_date(value)
        if not d or not 2000 < d.year <= 2100:
            raise ValueError(f"{name}: not a date ({value!r})")
        value = d
    else:
        lo, hi = EDITABLE_SETTINGS[name]
        value = float(value)
        if not lo <= value <= hi:
            raise ValueError(f"{name} must be between {lo} and {hi}")
    path = Path(path)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
        infos = {i.filename: i for i in z.infolist()}
    wb = files["xl/workbook.xml"].decode("utf-8")
    m = re.search(r'<sheet\b[^>]*\bname="Settings"[^>]*/>', wb)
    if not m:
        raise ValueError(f"{path.name} has no Settings sheet")
    rid = re.search(r'\br:id="([^"]+)"', m.group(0)) or re.search(r'\bid="([^"]+)"', m.group(0))
    rels = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
    t = re.search(r'<Relationship\b[^>]*\bId="%s"[^>]*>' % re.escape(rid.group(1)), rels)
    target = re.search(r'\bTarget="([^"]+)"', t.group(0)).group(1).lstrip("/")
    sheet = target if target.startswith("xl/") else "xl/" + target
    shared = []
    if "xl/sharedStrings.xml" in files:
        for si in re.findall(r"<si>(.*?)</si>", files["xl/sharedStrings.xml"].decode("utf-8"), re.S):
            shared.append(html.unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S))))
    xml = files[sheet].decode("utf-8")

    def text(cell):                       # the text in a cell's XML (shared or inline string)
        if 't="s"' in cell:
            v = re.search(r"<v>(\d+)</v>", cell)
            return shared[int(v.group(1))] if v else ""
        return html.unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", cell, re.S)))

    if isinstance(value, dt.date):           # Excel keeps a date as the number of days since 30.12.1899
        num_txt = str((value - dt.date(1899, 12, 30)).days)
    else:
        num_txt = repr(value) if value != int(value) else str(int(value))
    for row in re.finditer(r'<row\b[^>]*\br="(\d+)"[^>]*>(.*?)</row>', xml, re.S):
        r, body = row.group(1), row.group(2)
        a = re.search(r'<c\b[^>]*\br="A%s"[^>]*?(?:/>|>.*?</c>)' % r, body, re.S)
        if not a or text(a.group(0)).strip() != name:
            continue
        b = re.search(r'<c\b[^>]*\br="B%s"[^>]*?(?:/>|>.*?</c>)' % r, body, re.S)
        style = re.search(r'\bs="(\d+)"', b.group(0)) if b else None
        cell = '<c r="B%s"%s><v>%s</v></c>' % (r, ' s="%s"' % style.group(1) if style else "", num_txt)
        body2 = body.replace(b.group(0), cell, 1) if b else body.replace(a.group(0), a.group(0) + cell, 1)
        xml = xml[:row.start(2)] + body2 + xml[row.end(2):]
        break
    else:
        raise ValueError(f"{path.name}, Settings: no line {name} yet - run 'Upgrade the pension workbook' in the "
                         f"command pane (or add the line in Excel), then try again")
    files[sheet] = xml.encode("utf-8")
    shutil.copy2(path, path.with_name(path.stem + ".before_last_save" + path.suffix))
    import os
    fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=path.parent)
    os.close(fd)
    tmp = Path(tmp)
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for n, data in files.items():
                z.writestr(infos[n], data, compress_type=zipfile.ZIP_DEFLATED)
        os.replace(tmp, path)             # fails (PermissionError) while Excel has the file open
    finally:
        tmp.unlink(missing_ok=True)
    return value.isoformat() if isinstance(value, dt.date) else value


def _settings(path):
    raw = read_settings(path)
    s = {k: num(raw.get(k), v) for k, v in DEFAULTS.items()}
    s["Plan_Start_Year"] = int(num(raw.get("Plan_Start_Year"), 0))
    start_d = to_date(raw.get("Plan_Start_Date"))
    s["Plan_Start_Date"] = None
    if start_d:
        s["Plan_Start_Year"] = start_d.year - 1          # 01.01.2027 or 01.07.2027 -> the 2026 year-end values
        s["Plan_Start_Date"] = start_d.isoformat()
    if not s["Plan_Start_Year"]:
        raise SheetError(f"{path.name}, Settings: Plan_Start_Date is missing")
    s["_fx_raw"] = {"EUR": raw.get("Plan_EUR_CHF"), "GBP": raw.get("Plan_GBP_CHF")}
    t = raw.get("Capital_Tax_Tariff")
    s["Capital_Tax_Tariff"] = "Single" if not blank(t) and str(t).strip().lower().startswith("s") else "Married"
    s["Capital_Tax_pct"] = None if blank(raw.get("Capital_Tax_pct")) else num(raw.get("Capital_Tax_pct"))
    s["_frozen"] = to_date(raw.get("Start_Frozen_On"))
    end_d = to_date(raw.get("Plan_End_Date"))
    s["Plan_End_Date"] = None
    if end_d:
        if end_d.year <= s["Plan_Start_Year"]:
            raise SheetError(f"{path.name}, Settings: Plan_End_Date ({end_d:%d.%m.%Y}) must be after the start year "
                             f"{s['Plan_Start_Year']}")
        s["Horizon_Years"] = end_d.year - s["Plan_Start_Year"]
        s["Plan_End_Date"] = end_d.isoformat()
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
                        "note": "" if blank(r.get("Note")) else str(r.get("Note")),
                        "person_label": None if "Person" not in df.columns or blank(r.get("Person"))
                        else str(r.get("Person")).strip().removesuffix(".0")})
    # Person: initials (M, E ...) or 1/2. Two people at most; 1/2 keep their meaning, initials count in the
    # order they first appear (the first is person 1). Blank = person 1.
    labels = []
    for p in out:
        lb = p["person_label"]
        if lb and lb not in ("1", "2") and lb not in labels:
            labels.append(lb)
    if len(labels) > 2:
        raise SheetError(f"{path.name}, Pensions: Person must name at most two people (found {', '.join(labels)})")
    for p in out:
        lb = p["person_label"]
        p["person"] = (int(lb) if lb in ("1", "2") else labels.index(lb) + 1 if lb else 1) if "Person" in df.columns else None
    if s["Annual_Income"]:
        out.append({"name": "Other income (Settings)", "currency": "CHF", "amount": s["Annual_Income"],
                    "start": None, "end": None, "linked": True, "note": "Annual_Income in Settings"})
    for p in out:
        p["chf_today"] = p["amount"] * plan_fx[p["currency"]]
    return out


def _pension_warnings(pensions, s):
    """Things in the inputs that would count a pension twice."""
    w, seen, amounts = [], {}, {}
    listed = [p for p in pensions if p["name"] != "Other income (Settings)" and p["amount"]]
    for p in listed:
        key = p["name"].strip().lower()
        if key in seen:
            w.append(f"The pension '{p['name']}' appears twice in the Pensions sheet: both lines are counted.")
        seen[key] = p
        a = (p["currency"], round(p["amount"]))
        if a in amounts and amounts[a] != key:
            w.append(f"'{amounts[a]}' and '{p['name']}' have the same amount ({p['currency']} {p['amount']:,.0f}): "
                     "the same pension entered twice under two names? Both are counted.")
        amounts[a] = p["name"]
    if s["Annual_Income"] and listed:
        w.append(f"Settings → Annual_Income ({s['Annual_Income']:,.0f}) is counted on top of the Pensions sheet. "
                 "If it is the same pensions, set Annual_Income to 0.")
    return w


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
            ccy = "CHF" if blank(r.get("Currency")) else str(r.get("Currency")).strip().upper()
            if ccy not in ("CHF", "EUR", "GBP"):
                raise SheetError(f"{path.name}, Pots: Currency must be CHF, EUR or GBP (found '{r.get('Currency')}' for {name})")
            pots[name] = {"name": name, "country": "" if blank(r.get("Country")) else str(r.get("Country")).strip(),
                          "role": role, "locked_until": to_date(r.get("Locked_Until")),
                          "currency": ccy, "start_value": None if blank(r.get("Start_Value")) else num(r.get("Start_Value")),
                          "bonds_pct": num(r.get("Bonds_pct"), 0) if not blank(r.get("Bonds_pct")) else None,
                          "note": "" if blank(r.get("Note")) else str(r.get("Note"))}
    unknown = [n for n in names_in_capital if n not in pots]
    if pots and unknown and unknown != [MAIN_POT]:
        raise SheetError(f"{path.name}, Capital: pot(s) {', '.join(unknown)} are not in the Pots sheet "
                         f"(defined: {', '.join(pots)})")
    for n in names_in_capital:                       # older workbooks: one managed pot
        pots.setdefault(n, {"name": n, "country": "", "role": "Managed", "locked_until": None, "currency": "CHF",
                            "start_value": None, "bonds_pct": None, "note": ""})
    return pots


def load(path, expenses_by_year=None, spending_plan=None, settings_override=None):
    """spending_plan: {"source": name, "steps": [[year, CHF a year in today's money], ...]} replaces
    Settings → Annual_Spending_Plan (used for the scenario chosen on the forecast's pension page).
    settings_override: {"Real_Return_pct": 3.0} - values tried on screen, not saved (preview)."""
    s = _settings(path)
    ov = dict(settings_override or {})
    if "Plan_Start_Date" in ov:              # first, so that the end date is counted from the new start
        d = to_date(ov.pop("Plan_Start_Date"))
        if d:
            s["Plan_Start_Year"], s["Plan_Start_Date"] = d.year - 1, d.isoformat()
            if s["Plan_End_Date"]:
                s["Horizon_Years"] = max(1, int(s["Plan_End_Date"][:4]) - s["Plan_Start_Year"])
    for k, v in ov.items():
        if k == "Plan_End_Date":
            d = to_date(v)
            if d and d.year > s["Plan_Start_Year"]:
                s["Plan_End_Date"], s["Horizon_Years"] = d.isoformat(), d.year - s["Plan_Start_Year"]
        elif k in EDITABLE_SETTINGS:
            s[k] = float(v)
    steps = sorted((int(y), float(v)) for y, v in (spending_plan or {}).get("steps", []) if v)
    if steps:
        s["Annual_Spending_Plan_Setting"] = s["Annual_Spending_Plan"]
        s["Annual_Spending_Plan"] = steps[0][1]
    expenses_by_year = expenses_by_year or {}
    start, horizon = s["Plan_Start_Year"], int(s["Horizon_Years"])
    end = start + horizon
    infl, real = s["Inflation_pct"] / 100, s["Real_Return_pct"] / 100
    nom = (1 + real) * (1 + infl) - 1          # the Growth bucket's return a year (with inflation)
    safe_r = s["Safe_Return_pct"] / 100        # cash, bonds and gold (0 unless set)
    safe_years = s["Cash_Years"] + s["Bond_Years"]
    plan_fx, plan_fx_src = _plan_fx(s)
    pensions = _pensions(path, s, plan_fx)

    def income(y):                            # planned pension income in year y, in that year's francs
        tot = 0.0
        for p in pensions:
            f = _share_of_year(p, y)
            if f:
                tot += p["chf_today"] * f * ((1 + infl) ** (y - start) if p["linked"] else 1.0)
        return tot

    def spend_today(y):                       # planned spending in today's francs for year y
        if not steps:
            return s["Annual_Spending_Plan"]
        v = steps[0][1]
        for yy, vv in steps:
            if yy <= y:
                v = vv
        return v

    def spending(y):
        return spend_today(y) * (1 + infl) ** (y - start)

    # a plan starting during the year (e.g. 01.07.2027) withdraws only for the part of its first year
    sd = dt.date.fromisoformat(s["Plan_Start_Date"]) if s.get("Plan_Start_Date") else dt.date(start + 1, 1, 1)
    first_share = ((dt.date(sd.year, 12, 31) - sd).days + 1) / ((dt.date(sd.year + 1, 1, 1) - dt.date(sd.year, 1, 1)).days)

    def part(y):
        return first_share if y == start + 1 else 1.0

    def w_raw(y):                             # spending minus pensions in year y (negative = surplus income)
        return (spending(y) - income(y)) * part(y)

    def planned_w(y):                         # planned withdrawal in year y, in that year's francs
        return w_raw(y) if start < y <= end else 0.0

    # How the capital runs down: only the Growth holdings earn the return. Each year (January) the safe part
    # (cash, bonds, gold) is topped up from Growth to Cash_Years + Bond_Years of the coming withdrawals, the
    # year's withdrawal is paid from the safe part (from Growth once that is empty), then Growth earns its
    # return and the safe part Safe_Return_pct (0 unless set).
    def run(growth, safe, y, wfun, years):
        """Year-end totals after y; and how many years the money lasted (with a fraction for the last)."""
        path = []
        for n in range(years):
            t = y + n + 1
            want, left, k = 0.0, safe_years, 0
            while left > 0:
                part = min(1.0, left)
                want += max(wfun(t + k), 0) * part
                left -= part
                k += 1
            if safe < want and growth > 0:
                mv = min(want - safe, growth)
                growth, safe = growth - mv, safe + mv
            w, tot = wfun(t), growth + safe
            if w > tot:
                return path, n + (max(tot, 0) / w if w > 0 else 0)
            take = min(w, safe) if w > 0 else w
            safe, growth = safe - take, growth - (w - take)
            growth, safe = growth * (1 + nom), safe * (1 + safe_r)
            path.append(growth + safe)
        return path, float(years)

    def split(total, y):                      # the standard mix: the safe part at its target, the rest Growth
        want, left, k = 0.0, safe_years, 1
        while left > 0:
            part = min(1.0, left)
            want += max(planned_w(y + k), 0) * part
            left -= part
            k += 1
        safe = min(total, want)
        return total - safe, safe

    def _search(ok, hi):                      # the smallest value for which ok() is true (ok rises with it)
        lo = 0.0
        while not ok(hi):
            hi *= 2
            if hi > 1e12:
                return hi
        for _ in range(50):
            mid = (lo + hi) / 2
            lo, hi = (lo, mid) if ok(mid) else (mid, hi)
            if hi - lo < 1:
                break
        return hi

    def required(y):                          # capital needed at the end of year y (standard mix)
        n = end - y
        if n <= 0 or not any(planned_w(y + k) > 0 for k in range(1, n + 1)):
            return 0.0
        return _search(lambda c: run(*split(c, y), y, planned_w, n)[1] >= n - 1e-9,
                       sum(max(planned_w(y + k), 0) for k in range(1, n + 1)) or 1.0)

    def sustainable_spend(capital, y, growth=None):   # yearly spending (today's francs) the capital supports to the end
        n = end - y
        if n <= 0:
            return None
        g, sf = (growth, capital - growth) if growth is not None else split(capital, y)
        ok = lambda x: run(g, sf, y, lambda t: (x * (1 + infl) ** (t - start) - income(t)) * part(t), n)[1] >= n - 1e-9
        if not ok(0):
            return 0.0
        lo, hi = 0.0, max(capital / n, 1.0) * 2   # the largest spending that still lasts to the end
        while ok(hi) and hi < 1e12:
            lo, hi = hi, hi * 2
        for _ in range(50):
            mid = (lo + hi) / 2
            lo, hi = (mid, hi) if ok(mid) else (lo, mid)
            if hi - lo < 1:
                break
        return lo

    def lasts(capital, y, limit=60, growth=None):   # years the capital lasts at the planned spending
        g, sf = (growth, capital - growth) if growth is not None else split(capital, y)
        return run(g, sf, y, w_raw, limit)[1]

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
    unfilled = defaultdict(int)                       # lines prepared for a year end but without a value yet
    for _, r in cdf.iterrows():
        if blank(r["Year"]):
            continue
        y = int(num(r["Year"]))
        if blank(r.get("Value_CHF")) and blank(r.get("Value")) and not blank(r.get("Holding")):
            unfilled[y] += 1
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
    start_lines = _start_sheet(path)
    if start_lines:
        for hs_ in holdings.values():               # rows without a pot belong to the managed portfolio
            for h in hs_:
                if h["pot"] == MAIN_POT:
                    h["pot"] = MANAGED_POT
        pots = _pots_from_start(path, start_lines, sorted({h["pot"] for hs in holdings.values() for h in hs}))
    else:
        pots = _pots(path, sorted({h["pot"] for hs in holdings.values() for h in hs}))
    initial = None
    if start_lines and start not in holdings:
        initial = _start_split(start_lines, s, start, conv, span)
        holdings[start] = initial["holdings"]
    elif start_lines:
        initial = {"ignored": True, "frozen_on": s["_frozen"]}
    elif start not in holdings:
        initial = _initial_split(path, pots, s, start, conv, span)
        holdings[start] = initial["holdings"]
    elif any(p_["start_value"] for p_ in pots.values()):
        initial = {"ignored": True}               # the Capital sheet's start-year lines win
    actual = {y: sum(h["value"] for h in hs) for y, hs in holdings.items()}
    growth_of = {y: sum(h["value"] for h in hs if h["bucket"] == "Growth") for y, hs in holdings.items()}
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
        ss = sustainable_spend(a, y, growth_of[y])
        sus = ss * (1 + infl) ** (y + 1 - start) - income(y + 1) if ss is not None else a
        years.append({"year": y, "capital": a, "required": req, "surplus": a - req, "on_track": a >= req - 0.5,
                      "planned_next": nxt, "sustainable_next": sus, "adjust_next": sus - nxt,
                      "sustainable_spend_today": ss,
                      "lasts_years": lasts(a, y, growth=growth_of[y]), "remaining_years": end - y,
                      "withdrawn": flows.get(y, {}).get("withdrawn"), "planned_withdrawal": planned_w(y)})

    # ------------------------------------------------------------- paths for the charts
    plan_path, req_path, proj_path, cash_plan = [], [], [], []
    pp = run(growth_of[start], actual[start] - growth_of[start], start, planned_w, end - start)[0]
    for y in range(start, end + 1):
        p = actual[start] if y == start else (pp[y - start - 1] if y - start - 1 < len(pp) else 0)
        plan_path.append({"year": y, "value": max(p, 0)})
        req_path.append({"year": y, "value": required(y)})
        if y > start:
            per = {pn["name"]: pn["chf_today"] * _share_of_year(pn, y) * ((1 + infl) ** (y - start) if pn["linked"] else 1.0)
                   for pn in pensions}
            cash_plan.append({"year": y, "spending": spending(y), "income": income(y), "withdrawal": planned_w(y),
                              "by_pension": per})
    cp = run(growth_of[latest], actual[latest] - growth_of[latest], latest, planned_w, end - latest)[0]
    for y in range(latest, end + 1):
        c = actual[latest] if y == latest else (cp[y - latest - 1] if y - latest - 1 < len(cp) else 0)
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
    # Hold pots (the UK funds) are a reserve for the very end: in the total capital and the verdict, but not in
    # the buckets, their targets or the yearly refill.
    reserve = {n for n, p_ in pots.items() if p_["role"] == "Hold"}
    plan_h = lambda y: [h for h in holdings.get(y, []) if h["pot"] not in reserve]
    hs_plan = plan_h(latest)
    plan_capital = sum(h["value"] for h in hs_plan)
    bucket = {b: sum(h["value"] for h in hs_plan if h["bucket"] == b) for b in BUCKETS}
    can_sell = {b: sum(h["value"] for h in hs if h["bucket"] == b and h["pot"] in sellable_pots) for b in BUCKETS}
    target = {"Cash": span(latest, s["Cash_Years"]),
              "Bonds": span(latest + int(s["Cash_Years"]), s["Bond_Years"]),
              "Gold": s["Gold_pct"] / 100 * plan_capital}
    target["Growth"] = max(plan_capital - target["Cash"] - target["Bonds"] - target["Gold"], 0)

    sales = _sales(path, s)
    prev = max([y for y in holdings if y < latest], default=None)
    growth_change = None
    if prev is not None:
        g_prev = sum(h["value"] for h in plan_h(prev) if h["bucket"] == "Growth")
        g_sold = sum(x["proceeds"] for x in sales if x["year"] == latest and x["bucket"] == "Growth")
        if g_prev > 0:
            growth_change = (bucket["Growth"] + g_sold) / g_prev - 1
    g_start = sum(h["value"] for h in plan_h(start) if h["bucket"] == "Growth")
    gold_prev = sum(h["value"] for h in plan_h(prev) if h["bucket"] == "Gold") if prev is not None else 0
    gold_sold = sum(x["proceeds"] for x in sales if x["year"] == latest and x["bucket"] == "Gold")
    gold_change = (bucket["Gold"] + gold_sold) / gold_prev - 1 if gold_prev > 0 else None
    refill = _refill(bucket, target, growth_change, bucket["Growth"] >= g_start, span(latest, s["Safety_Floor_Years"]),
                     s["Gold_Band_pct"] / 100, can_sell)
    refill["from_pots"] = sorted(sellable_pots)
    refill["plan"] = _action_plan(refill, hs_plan, sellable_pots, bucket, target, s, latest,
                                  planned_w(latest + 1), growth_change, gold_change)
    refill["not_sold"] = [{"name": r["name"], "why": f"locked until {r['locked_until']:%d.%m.%Y}" if r["locked"]
                           else "left as is"} for r in pot_rows if not r["sellable"]]

    # ------------------------------------------------------------- private-investor checks per year
    checks = []
    def net_income(y):                        # Net_Taxable_Income, or until it is known 90% of that year's pensions
        return s["Net_Taxable_Income"] if s["Net_Taxable_Income"] > 0 else NET_OF_PENSIONS * income(y)

    def gains_limit_of(y):
        return s["Gains_Limit_pct"] / 100 * net_income(y)
    net_source = ("Settings (Net_Taxable_Income)" if s["Net_Taxable_Income"] > 0
                  else f"estimate: {NET_OF_PENSIONS:.0%} of the planned pensions of each year")
    for y in sorted({x["year"] for x in sales}):
        sy = [x for x in sales if x["year"] == y]
        gains = sum(x["gain"] for x in sy if x["gain"] is not None)
        proceeds = sum(x["proceeds"] for x in sy)
        base = actual.get(y - 1)
        short = [x for x in sy if x["held_ok"] is False]
        gains_limit = gains_limit_of(y)
        checks.append({"year": y, "sales": len(sy), "gains": gains, "gains_limit": gains_limit,
                       "net_income": net_income(y), "gains_ok": gains_limit <= 0 or gains <= gains_limit,
                       "turnover": 2 * proceeds, "turnover_limit": s["Turnover_Multiple"] * base if base else None,
                       "turnover_ok": (2 * proceeds <= s["Turnover_Multiple"] * base) if base else None,
                       "short_holdings": len(short), "holding_ok": not short})

    # ------------------------------------------------------------- inputs for the 5-year scenarios (run in the page)
    locked_pots = [r for r in pot_rows if r["locked"]]
    locked_value = sum(r["value"] for r in locked_pots)
    lock_until = min((r["locked_until"] for r in locked_pots if r["locked_until"]), default=None)
    managed_now = {b: sum(h["value"] for h in hs_plan if h["bucket"] == b and h["pot"] in sellable_pots) for b in BUCKETS}
    scenario = {
        "from_year": latest, "plan_start": start, "managed": managed_now,
        "locked": {"value": locked_value, "until": lock_until, "names": [r["name"] for r in locked_pots],
                   "tax_rate": capital_tax(locked_value, s["Capital_Tax_Tariff"], s["Capital_Tax_pct"]) / locked_value
                   if locked_value else 0.0},
        "reserve": sum(h["value"] for h in hs if h["pot"] in reserve),
        "spending_today": s["Annual_Spending_Plan"], "inflation_pct": s["Inflation_pct"],
        "spending_steps": [[y, v] for y, v in steps],
        "real_return_pct": s["Real_Return_pct"],
        "pensions": [{"name": pn["name"], "currency": pn["currency"], "chf_today": pn["chf_today"],
                      "start": pn["start"], "end": pn["end"], "linked": pn["linked"]} for pn in pensions],
        "cash_years": s["Cash_Years"], "bond_years": s["Bond_Years"], "floor_years": s["Safety_Floor_Years"],
        "gold_pct": s["Gold_pct"], "gold_band_pct": s["Gold_Band_pct"],
        "last_growth_change": growth_change, "growth_start": g_start,
    }

    last = years[-1] if years else None
    settings = {k: v for k, v in s.items() if not k.startswith("_")}
    return {
        "file": path.name, "settings": settings, "nominal_return_pct": nom * 100,
        "gap_today": s["Annual_Spending_Plan"] - income(start + 1) / (1 + infl),
        "start_year": start, "end_year": end, "latest_year": latest,
        "plan_end_date": s["Plan_End_Date"] or f"{end}-12-31",
        "plan_start_date": s["Plan_Start_Date"] or f"{start + 1}-01-01", "plan_start_set": bool(s["Plan_Start_Date"]),
        "first_year_share": first_share,
        "years_to_end": ((dt.date.fromisoformat(s["Plan_End_Date"]) if s["Plan_End_Date"] else dt.date(end, 12, 31))
                         - dt.date.today()).days / 365.25, "years": years, "flows": list(flows.values()),
        "plan_path": plan_path, "required_path": req_path, "projection": proj_path, "cash_plan": cash_plan,
        "actual_path": [{"year": y, "value": actual[y]} for y in sorted(actual) if start <= y <= end],
        "end_value_projected": proj_path[-1]["value"], "end_value_today": end_today,
        "scenario": scenario,
        "spending_plan": {"source": (spending_plan or {}).get("source"), "steps": [[y, v] for y, v in steps]} if steps
        else {"source": "Settings → Annual_Spending_Plan", "steps": [[start + 1, s["Annual_Spending_Plan"]]]},
        "pensions": pensions, "pension_warnings": _pension_warnings(pensions, s), "plan_fx": plan_fx, "plan_fx_source": plan_fx_src, "initial": initial,
        "unfilled": dict(unfilled), "start_frozen_on": s["_frozen"],
        "pots": pot_rows, "holdings": hs, "buckets": bucket, "plan_capital": plan_capital,
        "reserve": {"total": sum(h["value"] for h in hs if h["pot"] in reserve), "pots": sorted(reserve),
                    "by_bucket": {b: sum(h["value"] for h in hs if h["pot"] in reserve and h["bucket"] == b) for b in BUCKETS}}, "bucket_targets": target, "can_sell": can_sell,
        "growth_change": growth_change, "gold_change": gold_change,
        "gains_limit_next": gains_limit_of(latest + 1), "net_income_next": net_income(latest + 1),
        "net_income_source": net_source,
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


def _initial_split(path, pots, s, start, conv, span):
    """The start year built from the Pots sheet: each pot's Start_Value, split by the plan.
    Hold pots: Bonds_pct in bonds, the rest in shares. Locked pots: shares.
    Managed pots: cash = the next Cash_Years of withdrawals, bonds = the Bond_Years after (less the
    bonds already in the Hold pots), gold = Gold_pct of the whole capital, shares = the rest."""
    given = [p for p in pots.values() if p["start_value"]]
    if not given:
        raise SheetError(f"{path.name}: no start values. Enter each pot's Start_Value in the Pots sheet "
                         f"(or lines for {start} in the Capital sheet)")
    day = dt.date(start, 12, 31)
    chf = {p["name"]: (p["start_value"] if p["currency"] == "CHF" else conv.chf(p["start_value"], p["currency"], day))
           for p in given}
    total = sum(chf.values())
    out, rows = [], []

    def put(p, bucket, value):
        if value > 0.5:
            out.append({"pot": p["name"], "account": "", "holding": f"{bucket} (start, from the plan)", "isin": "",
                        "bucket": bucket, "value": value, "currency": "CHF", "local_value": None, "cost": None})

    held_bonds = 0.0
    for p in given:
        if p["role"] == "Hold" or (p["locked_until"] and p["locked_until"] > dt.date(start + 1, 1, 15)):
            b = chf[p["name"]] * (p["bonds_pct"] or 0) / 100 if p["role"] == "Hold" else 0.0
            put(p, "Bonds", b)
            put(p, "Growth", chf[p["name"]] - b)
            held_bonds += b
            rows.append({"pot": p["name"], "currency": p["currency"], "start_value": p["start_value"], "chf": chf[p["name"]],
                         "how": "left as is" if p["role"] == "Hold" else "locked: shares",
                         "split": {"Cash": 0.0, "Bonds": b, "Gold": 0.0, "Growth": chf[p["name"]] - b}})
    managed = [p for p in given if p["role"] == "Managed" and not (p["locked_until"] and p["locked_until"] > dt.date(start + 1, 1, 15))]
    want = {"Cash": span(start, s["Cash_Years"]),
            "Bonds": max(span(start + int(s["Cash_Years"]), s["Bond_Years"]) - held_bonds, 0),
            "Gold": s["Gold_pct"] / 100 * total}
    for p in managed:                                 # the first managed pot takes the targets, the next ones the rest
        left = chf[p["name"]]
        split = {}
        for b in ("Cash", "Bonds", "Gold"):
            split[b] = min(want[b], left)
            want[b] -= split[b]
            left -= split[b]
        split["Growth"] = left
        for b, v in split.items():
            put(p, b, v)
        rows.append({"pot": p["name"], "currency": p["currency"], "start_value": p["start_value"], "chf": chf[p["name"]],
                     "how": "split by the plan", "split": split})
    short = {b: v for b, v in want.items() if v > 0.5}
    return {"year": start, "holdings": out, "rows": rows, "total": total, "short": short, "ignored": False}


# ------------------------------------------------------------------ the Start sheet
def _start_sheet(path):
    """Item | Kind | Currency | Value | Bucket | Note. Kind: Hold (not managed by the plan; Bucket =
    Growth or Bonds), Pension (taxed on withdrawal: 2nd pillar, 3rd pillar) or Cash."""
    df = _optional(path, "Start", ["Item", "Kind", "Value"])
    if df is None:
        return None
    out = []
    for _, r in df.iterrows():
        if blank(r["Item"]):
            continue
        k = "" if blank(r["Kind"]) else str(r["Kind"]).strip().lower()
        kind = ("Hold" if k.startswith("hold") else "Cash" if k.startswith("cash") else "Locked" if k.startswith("lock")
                else "Pension" if k else "")
        if not kind:
            raise SheetError(f"{path.name}, Start: Kind must be Hold, Pension (taxed), Locked or Cash (for {r['Item']})")
        ccy = "CHF" if blank(r.get("Currency")) else str(r.get("Currency")).strip().upper()
        if ccy not in ("CHF", "EUR", "GBP"):
            raise SheetError(f"{path.name}, Start: Currency must be CHF, EUR or GBP (for {r['Item']})")
        b = "Growth" if blank(r.get("Bucket")) else str(r.get("Bucket")).strip().capitalize()
        locked = to_date(r.get("Locked_Until"))
        if kind == "Locked" and locked is None:
            raise SheetError(f"{path.name}, Start: {r['Item']} is Locked - give its Locked_Until date")
        if kind in ("Hold", "Locked") and b not in ("Growth", "Bonds", "Cash", "Gold"):
            raise SheetError(f"{path.name}, Start: Bucket must be Growth, Bonds, Gold or Cash (for {r['Item']})")
        out.append({"item": str(r["Item"]).strip(), "kind": kind, "currency": ccy,
                    "value": None if blank(r["Value"]) else num(r["Value"]), "bucket": b, "locked_until": locked,
                    "note": "" if blank(r.get("Note")) else str(r.get("Note"))})
    return out or None


def _pots_from_start(path, lines, names_in_capital):
    pots = {}
    for ln in lines:
        if ln["kind"] == "Hold":
            pots[ln["item"]] = {"name": ln["item"], "country": "", "role": "Hold", "locked_until": None,
                                "currency": ln["currency"], "start_value": ln["value"], "bonds_pct": None,
                                "note": "not managed by the plan: counted, never traded"}
        elif ln["kind"] == "Locked":
            pots[ln["item"]] = {"name": ln["item"], "country": "CH", "role": "Managed", "locked_until": ln["locked_until"],
                                "currency": ln["currency"], "start_value": ln["value"], "bonds_pct": None,
                                "note": f"locked until {ln['locked_until']:%d.%m.%Y}: counted, then taxed and managed"}
    pots[MANAGED_POT] = {"name": MANAGED_POT, "country": "CH", "role": "Managed", "locked_until": None,
                         "currency": "CHF", "start_value": None, "bonds_pct": None,
                         "note": "Swiss pension capital after tax + Swiss cash: managed by the plan"}
    unknown = [n for n in names_in_capital if n not in pots]
    if unknown:
        raise SheetError(f"{path.name}, Capital: pot(s) {', '.join(unknown)} unknown - use "
                         f"{', '.join(pots)}")
    return pots


def capital_tax(amount, tariff="Married", pct=None):
    """Estimated tax on a capital payout from pension savings (all payouts of the year together)."""
    if amount <= 0:
        return 0.0
    if pct is not None:
        return amount * pct / 100
    if amount >= 750000:
        return amount * 0.086
    tax, left = 0.0, amount
    for width, rate in CAPITAL_TAX[tariff]:
        part = min(left, width)
        tax += part * rate / 100
        left -= part
        if left <= 0:
            break
    return tax


def _start_split(lines, s, start, conv, span):
    """The first year: values in CHF, the withdrawal tax on the pension capital, the managed capital
    and its split into the four buckets by the plan's rules. Every step is kept for the dashboard."""
    day = dt.date(start, 12, 31)
    rows = []
    for ln in lines:
        v = ln["value"] or 0.0
        chf = v if ln["currency"] == "CHF" else conv.chf(v, ln["currency"], day)
        rows.append({**ln, "chf": chf})
    taxed = sum(r["chf"] for r in rows if r["kind"] == "Pension")
    tax = capital_tax(taxed, s["Capital_Tax_Tariff"], s["Capital_Tax_pct"])
    cash_in = sum(r["chf"] for r in rows if r["kind"] == "Cash")
    managed = taxed - tax + cash_in
    held = {b: sum(r["chf"] for r in rows if r["kind"] == "Locked" and r["bucket"] == b) for b in BUCKETS}   # counts for the targets
    held_uk = {b: sum(r["chf"] for r in rows if r["kind"] == "Hold" and r["bucket"] == b) for b in BUCKETS}
    held_locked = {b: sum(r["chf"] for r in rows if r["kind"] == "Locked" and r["bucket"] == b) for b in BUCKETS}
    for r in rows:                                    # the tax due when a locked pension account is withdrawn
        if r["kind"] == "Locked":
            r["tax_later"] = capital_tax(r["chf"], s["Capital_Tax_Tariff"], s["Capital_Tax_pct"])
    plan_total = managed + sum(held.values())                 # the capital the buckets are built from
    total = plan_total + sum(held_uk.values())                # + the UK reserve: the whole capital
    cash_years, bond_years = s["Cash_Years"], s["Bond_Years"]
    need = {"Cash": span(start, cash_years), "Bonds": span(start + int(cash_years), bond_years)}
    want = {"Cash": max(need["Cash"] - held["Cash"], 0), "Bonds": max(need["Bonds"] - held["Bonds"], 0),
            "Gold": max(s["Gold_pct"] / 100 * plan_total - held["Gold"], 0)}
    split, left = {}, managed
    for b in ("Cash", "Bonds", "Gold"):
        split[b] = min(want[b], left)
        left -= split[b]
    split["Growth"] = left
    holdings = []
    for r in rows:
        if r["kind"] in ("Hold", "Locked") and r["chf"] > 0.5:
            holdings.append({"pot": r["item"], "account": "", "holding": r["item"], "isin": "", "bucket": r["bucket"],
                             "value": r["chf"], "currency": r["currency"],
                             "local_value": r["value"] if r["currency"] != "CHF" else None, "cost": None})
    for b, v in split.items():
        if v > 0.5:
            holdings.append({"pot": MANAGED_POT, "account": "", "holding": f"{b} (start, from the plan)", "isin": "",
                             "bucket": b, "value": v, "currency": "CHF", "local_value": None, "cost": v})
    return {"year": start, "lines": rows, "taxed": taxed, "tax": tax,
            "tax_rate": tax / taxed * 100 if taxed else 0.0,
            "tax_how": f"{s['Capital_Tax_pct']}% (Settings)" if s["Capital_Tax_pct"] is not None
            else f"Solothurn tariff for capital payouts incl. federal tax, {s['Capital_Tax_Tariff'].lower()}",
            "cash_in": cash_in, "managed": managed, "held": held, "held_uk": held_uk, "held_locked": held_locked,
            "total": total, "plan_total": plan_total, "reserve": sum(held_uk.values()),
            "need": need, "want": want, "split": split,
            "withdrawals": [{"year": start + k, "amount": max(_w, 0)} for k, _w in
                            ((k, span(start + k - 1, 1)) for k in range(1, int(cash_years + bond_years) + 1))],
            "short": {b: want[b] - split[b] for b in ("Cash", "Bonds", "Gold") if want[b] - split[b] > 0.5},
            "holdings": holdings, "ignored": False, "mode": "start_sheet"}
