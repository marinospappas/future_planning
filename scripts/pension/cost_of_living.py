"""
Cost of Living Forecast: living expenses by scenario (data/<env>/pension/Cost of Living.xlsx) plus the
taxes each scenario would cost, worked out here with the pensions and capital of the pension plan.

Workbook, as the dashboard reads it:
  Scenario sheets  every sheet whose name starts with "Scenario". The last word of the name says where you
                   would be resident: UK, CH or GR (e.g. "Scenario 1 UK"). Above the table: input rows
                   (weeks in each country, "Contingency" %). The table starts at the row whose column A says
                   "Item": Item | | Currency | Amount | Per | Times a year | ... | Status | Note.
                   Rows with only column A filled are group headings.
  Tax settings     Setting | Value rows, then "Pension | Person" rows (who gets which pension).

Taxes are estimates with the 2026 rules (sources in the constants below), in today's money, for one year
in each period: from the plan's first year, and from each later year in which a pension starts.
"""
from openpyxl import load_workbook

from common.sheets import SheetError, blank, num

# ------------------------------------------------------------------ 2026 rules
UK = {  # gov.uk rates and allowances 2026/27
    "pa": 12570, "pa_taper_from": 100000, "basic_band": 37700, "higher_to": 125140,
    "rates": (0.20, 0.40, 0.45), "div_allow": 500, "div_rates": (0.1075, 0.3575, 0.3935),
    "cgt_exempt": 3000, "cgt_rates": (0.18, 0.24), "foreign_pension_share": 0.90,
}
# Solothurn basic tariff 2026 (StVO Nr. 20 § 1bis): rate on the slice above each threshold
SO_INCOME = [(0, 0.0), (12400, 0.045), (16500, 0.05), (20600, 0.065), (23700, 0.08), (25800, 0.09),
             (28900, 0.095), (40200, 0.10), (55700, 0.105), (101100, 0.115)]
SO_FLAT_FROM, SO_FLAT = 319900, 0.105        # from 319,900 the whole income at 10.5%
SO_SPLIT = 1.9                               # married: 1.9 x tax on (income / 1.9)
SO_CANTON = 1.04                             # Staatssteuerfuss 2026
SO_PERSONAL = 60                             # personal tax 2 x CHF 30
SO_INS_DED = 5200                            # insurance deduction, married
SO_WEALTH = [(0, 0.00075), (50000, 0.001), (100000, 0.00125), (150000, 0.001), (1000000, 0.0014),
             (2000000, 0.0015), (3000000, 0.0013)]
FED_MARRIED = [(29700, 0.01), (53400, 0.02), (61300, 0.03), (79100, 0.04), (94900, 0.05), (108700, 0.06),
               (120600, 0.07), (130500, 0.08), (138400, 0.09), (144300, 0.10), (148300, 0.11), (150400, 0.12),
               (152400, 0.13)]                # ESTV 2026 married tariff
FED_FLAT_FROM, FED_FLAT = 941400, 0.115
FED_INS_DED = 5500                           # married, no 2nd/3rd pillar contributions
GR_SCALE = [(0, 0.09), (10000, 0.20), (20000, 0.26), (30000, 0.34), (40000, 0.39), (60000, 0.44)]  # from 2026
GR_PENSION_REDUCTION, GR_FLAT = 777, 0.07

SETTINGS = {"Investment_Income_pct": 1.5, "UK_Gain_Share_pct": 30, "Person1_Capital_Share_pct": 50,
            "CH_Commune_pct": 115, "CH_Church_pct": 0, "CH_AHV_CHF_per_year": 0, "CH_AHV_Last_Year": None,
            "CH_Fed_Married_Deduction": 2800, "CH_Wealth_Tax_Free": 100000, "GR_Flat_Tax_Regime": "Yes"}
WHERE = {"UK": "uk", "CH": "ch", "GR": "gr"}


def ladder(x, steps):
    """Progressive tariff: steps = [(from, marginal rate)]."""
    t = 0.0
    for i, (lo, r) in enumerate(steps):
        hi = steps[i + 1][0] if i + 1 < len(steps) else float("inf")
        if x > lo:
            t += (min(x, hi) - lo) * r
    return t


def f0(v):
    return f"{v:,.0f}"


# ------------------------------------------------------------------ workbook
def _end_date(x):
    """An 'Ends on' cell: a date (Excel date, 2032-12-31 or 31.12.2032); anything else = no end."""
    import datetime as dt
    if isinstance(x, dt.datetime):
        return x.date()
    if isinstance(x, dt.date):
        return x
    if isinstance(x, str):
        t = x.strip()
        for f in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"):
            try:
                return dt.datetime.strptime(t, f).date()
            except ValueError:
                pass
    return None


def _scenarios(wb, wbv, path, overrides=None):
    overrides = overrides or {}
    out = []
    for ws in wb.worksheets:
        if not ws.title.lower().startswith("scenario"):
            continue
        wv = wbv[ws.title]
        where = WHERE.get(ws.title.split()[-1].upper())
        title = str(ws["A1"].value or ws.title).strip()
        inputs, hdr, cont, cont_row, cont_saved = {}, None, 0.0, None, 0.0
        for r in range(2, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if isinstance(a, str) and a.strip() == "Item":
                hdr = r
                break
            d = wv.cell(r, 4).value
            if isinstance(a, str) and isinstance(d, (int, float)):
                inputs[f"$D${r}"] = d
                if a.lower().startswith("contingency"):
                    cont_row, cont_saved = r, float(d)
                    cont = float(overrides.get((ws.title, r), d))   # unsaved % from the screen (preview)
        if hdr is None:
            raise SheetError(f"{path.name}, {ws.title}: no row with 'Item' in column A (the table's header).")
        weeks = {k: v for k, v in inputs.items() if k != f"$D${cont_row}"}
        labels = {f"$D${r}": str(ws.cell(r, 1).value).strip() for r in range(2, hdr)}
        # "Ends on" (column K, or a column with that heading): a date on a group line ends the whole group,
        # a date on an item line ends that item; the plan spends less from the day after.
        ends_col = next((c for c in range(1, ws.max_column + 1)
                         if str(ws.cell(hdr, c).value or "").strip().lower().startswith(("ends", "end date", "until"))), 11)
        groups, group = [], None
        for r in range(hdr + 1, ws.max_row + 1):
            a, c, d = ws.cell(r, 1).value, ws.cell(r, 3).value, wv.cell(r, 4).value
            if blank(a):
                continue
            a = str(a).strip()
            if a.lower().startswith(("subtotal", "contingency", "total", "in gbp", "in eur", "a month")):
                break
            ccy = None if blank(c) else str(c).strip().upper()
            if ccy is None:
                e = overrides.get(("ends", ws.title, r), ws.cell(r, ends_col).value)   # unsaved date from the screen
                group = {"name": a, "row": r, "items": [], "ends": _end_date(e), "ends_saved": _end_date(ws.cell(r, ends_col).value)}
                groups.append(group)
                continue
            if ccy not in ("CHF", "EUR", "GBP"):
                raise SheetError(f"{path.name}, {ws.title} row {r}: currency must be CHF, EUR or GBP (found '{c}').")
            per = str(ws.cell(r, 5).value or "year").strip().lower()
            times_f = ws.cell(r, 6).value
            if isinstance(times_f, str) and times_f.startswith("="):
                key = times_f[1:].strip().upper()
                if "$" not in key:                       # =D4 -> $D$4
                    key = "$" + key[0] + "$" + key[1:]
                times = inputs.get(key)
                times_lab = labels.get(key, "")
                if times is None:
                    times = num(wv.cell(r, 6).value, 0)
            else:
                times, times_lab = num(times_f, 12 if per == "month" else 1), ""
            if group is None:
                group = {"name": "Other", "row": None, "items": [], "ends": None, "ends_saved": None}
                groups.append(group)
            amount = overrides.get((ws.title, r), num(d, 0))   # unsaved amount from the screen (preview)
            group["items"].append({"row": r, "item": a, "currency": ccy, "amount": amount, "per": per, "times": times,
                                   "times_label": times_lab, "status": str(ws.cell(r, 9).value or "").strip(),
                                   "note": str(ws.cell(r, 10).value or "").strip(),
                                   "ends_own": _end_date(ws.cell(r, ends_col).value),
                                   "ends": _end_date(ws.cell(r, ends_col).value) or group["ends"]})
        for g in groups:
            for k in ("ends", "ends_saved"):
                g[k] = g[k].isoformat() if g[k] else None
            for it in g["items"]:
                for k in ("ends", "ends_own"):
                    it[k] = it[k].isoformat() if it[k] else None
        income, on = [], False
        for r in range(hdr + 1, ws.max_row + 1):          # optional block "Other income" below the totals
            a, c, d = ws.cell(r, 1).value, ws.cell(r, 3).value, wv.cell(r, 4).value
            if blank(a):
                continue
            a = str(a).strip()
            if a == "Other income":
                on = True
                continue
            if on and a.lower().startswith("other income"):
                break
            if on and not blank(c) and str(c).strip().upper() in ("CHF", "EUR", "GBP"):
                income.append({"item": a, "currency": str(c).strip().upper(), "amount": num(d, 0),
                               "times": num(wv.cell(r, 6).value, 1) or 1, "note": str(ws.cell(r, 10).value or "").strip()})
        out.append({"sheet": ws.title, "title": title, "where": where, "contingency_pct": cont * 100,
                    "contingency_row": cont_row, "contingency_saved_pct": cont_saved * 100,
                    "inputs": [{"label": labels.get(k, k), "value": v} for k, v in weeks.items()], "groups": groups,
                    "income": income})
    if not out:
        raise SheetError(f"{path.name}: no sheet whose name starts with 'Scenario'.")
    return out


def _tax_settings(wbv):
    s, persons = dict(SETTINGS), {}
    if "Tax settings" not in wbv.sheetnames:
        return s, persons
    ws, mode = wbv["Tax settings"], "settings"
    for r in range(1, ws.max_row + 1):
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        if blank(a):
            continue
        a = str(a).strip()
        if a == "Pension":
            mode = "persons"
            continue
        if mode == "settings" and a in SETTINGS:
            s[a] = b if not blank(b) else (None if a == "CH_AHV_Last_Year" else SETTINGS[a])
        elif mode == "persons":
            persons[a.lower()] = 2 if num(b, 1) == 2 else 1
    return s, persons


# ------------------------------------------------------------------ taxes
def _year(d):
    if d is None or blank(d):
        return None
    return int(str(d)[:4])


def _who(x, persons):
    """1 or 2: the Pensions sheet's Person column, else the old 'Tax settings' list, else 1."""
    return x["person"] if x.get("person") in (1, 2) else persons.get(x["name"].lower(), 1)


def _paid(p, y):
    s, e = _year(p.get("start")), _year(p.get("end"))
    return (s is None or s <= y) and (e is None or e >= y)


def _line(label, value, how="", strong=False):
    return {"label": label, "value": value, "how": how, "strong": strong}


def _names(pens):
    """{1: 'M', 2: 'E'} from the Pensions sheet's Person column, else 'Person 1' / 'Person 2'."""
    out = {1: "Person 1", 2: "Person 2"}
    for x in pens:
        lb = x.get("person_label")
        if x.get("person") in (1, 2) and lb and lb not in ("1", "2"):
            out[x["person"]] = lb
    return out


def tax_uk(y, pens, inv_chf, spend_chf, fx, st, persons, names):
    g = fx["GBP"]
    share = {1: num(st["Person1_Capital_Share_pct"], 50) / 100}
    share[2] = 1 - share[1]
    gain_share = num(st["UK_Gain_Share_pct"], 30) / 100
    sections, people, inc_total = [], {}, 0.0
    for p in (1, 2):
        mine = [x for x in pens if _who(x, persons) == p]
        ukp = sum(x["amount"] for x in mine if x["currency"] == "GBP")
        frp_full = sum(x["chf_today"] for x in mine if x["currency"] != "GBP") / g
        frp = frp_full * UK["foreign_pension_share"]
        ns = ukp + frp
        div = inv_chf / g * share[p]
        pa = max(0.0, UK["pa"] - max(0.0, (ns + div - UK["pa_taper_from"]) / 2))
        tns = max(0.0, ns - pa)
        bb, hl = UK["basic_band"], UK["higher_to"]
        itx = UK["rates"][0] * min(tns, bb) + UK["rates"][1] * max(0, min(tns, hl) - bb) + UK["rates"][2] * max(0, tns - hl)
        tdv = max(0.0, div - max(0.0, pa - ns))
        dvx = max(0.0, tdv - UK["div_allow"])
        dvb = max(0.0, min(dvx, bb - tns - min(tdv, UK["div_allow"])))
        dtx = UK["div_rates"][0] * dvb + UK["div_rates"][1] * (dvx - dvb)
        inc_total += itx + dtx
        people[p] = {"tns": tns, "tdv": tdv}
        plist = ", ".join(f"{x['name']} {x['currency']} {f0(x['amount'])}" for x in mine) or "none"
        sections.append({"title": names[p], "lines": [
            _line("Pensions paid", None, plist),
            _line("UK pensions", ukp, "GBP pensions in full"),
            _line("Foreign pensions, taxable part", frp, f"{f0(frp_full)} × 90% (UK taxes 90% of foreign pensions)"),
            _line("Investment income (taxed as dividends)", div, f"CHF {f0(inv_chf)} ÷ {g:.4f} × {share[p]:.0%} ({names[p]}'s share of the capital)"),
            _line("Personal allowance", pa, "£12,570, less £1 per £2 of income above £100,000"),
            _line("Taxable pension income", tns, f"{f0(ns)} − {f0(pa)}"),
            _line("Income tax on pensions", itx, "20% up to £37,700 taxable, 40% up to £125,140, 45% above", True),
            _line("Taxable dividends", tdv, "after any unused personal allowance"),
            _line("Dividend tax", dtx, f"first £500 tax-free; then 10.75% in the basic band ({f0(dvb)}), 35.75% above", True),
        ]})
    spend = spend_chf / g
    inn = sum(x["chf_today"] for x in pens) / g + inv_chf / g
    w = max(0.0, spend + inc_total - inn)
    hh = [_line("Income and dividend tax", inc_total, f"{names[1]} + {names[2]}"),
          _line("Living expenses", spend, f"CHF {f0(spend_chf)} ÷ {g:.4f}"),
          _line("Pensions (gross) + investment income", inn, ""),
          _line("Taken from capital", w, "expenses + tax − pensions − investment income")]
    cgt = 0.0
    for p in (1, 2):
        gains = w * gain_share * share[p]
        tg = max(0.0, gains - UK["cgt_exempt"])
        room = max(0.0, UK["basic_band"] - people[p]["tns"] - people[p]["tdv"])
        c = UK["cgt_rates"][0] * min(tg, room) + UK["cgt_rates"][1] * max(0, tg - room)
        cgt += c
        hh.append(_line(f"Capital gains tax, {names[p]}", c,
                        f"gains {f0(gains)} ({gain_share:.0%} of withdrawals × {share[p]:.0%}) − £3,000 exempt; 18% in the basic band, 24% above"))
    total = inc_total + cgt
    hh.append(_line("Total UK tax", total, "GBP", True))
    sections.append({"title": "Household", "lines": hh})
    parts = [{"name": "Income tax on pensions", "chf": sum(l["value"] for s in sections[:2] for l in s["lines"] if l["label"] == "Income tax on pensions") * g},
             {"name": "Dividend tax", "chf": sum(l["value"] for s in sections[:2] for l in s["lines"] if l["label"] == "Dividend tax") * g},
             {"name": "Capital gains tax", "chf": cgt * g}]
    return {"ccy": "GBP", "total": total, "total_chf": total * g, "parts": parts, "sections": sections}


def uk_rent_tax(rent_gbp, st, names, fx):
    """UK tax on UK rental profit of non-residents (British citizens keep the personal allowance)."""
    if rent_gbp <= 0:
        return 0.0, []
    sh = num(st["Person1_Capital_Share_pct"], 50) / 100
    lines, tot = [], 0.0
    for p, share in ((1, sh), (2, 1 - sh)):
        part = rent_gbp * share
        t = 0.2 * max(0.0, part - UK["pa"])
        tot += t
        lines.append(_line(f"UK tax on the rent, {names[p]}", t * fx["GBP"],
                           f"£{f0(part)} ({share:.0%}) − £{f0(UK['pa'])} personal allowance, 20% on the rest; in CHF"))
    return tot * fx["GBP"], lines


def tax_ch(y, pens, inv_chf, taxable_capital, st, other=None, names=None, fx=None):
    mult = SO_CANTON + num(st["CH_Commune_pct"], 115) / 100 + num(st["CH_Church_pct"], 0) / 100
    pchf = sum(x["chf_today"] for x in pens)
    inc = pchf + inv_chf
    other = other or []
    rent = sum(o["chf"] for o in other)                # foreign rent: not taxed here, but counts for the rate
    tc = max(0.0, inc - SO_INS_DED)

    def so_tax(x):
        return SO_FLAT * x if x / SO_SPLIT >= SO_FLAT_FROM else SO_SPLIT * ladder(x / SO_SPLIT, SO_INCOME)
    rate_c = so_tax(tc + rent) / (tc + rent) if tc + rent > 0 else 0.0
    simple = rate_c * tc
    cc = simple * mult + SO_PERSONAL
    mar = num(st["CH_Fed_Married_Deduction"], 2800)
    tf = max(0.0, inc - FED_INS_DED - mar)

    def fed_tax(x):
        return FED_FLAT * x if x > FED_FLAT_FROM else ladder(x, [(0, 0.0)] + FED_MARRIED)
    rate_f = fed_tax(tf + rent) / (tf + rent) if tf + rent > 0 else 0.0
    fed = rate_f * tf
    uk_rent, uk_lines = uk_rent_tax(sum(o["amount"] * o["times"] for o in other if o["currency"] == "GBP"), st,
                                    names or {1: "Person 1", 2: "Person 2"}, fx or {"GBP": 1.0})
    free = num(st["CH_Wealth_Tax_Free"], 100000)
    tw = max(0.0, taxable_capital - free)
    wsimple = ladder(tw, SO_WEALTH)
    wt = wsimple * mult
    last = st.get("CH_AHV_Last_Year")
    ahv = num(st["CH_AHV_CHF_per_year"], 0) if (not blank(last) and y <= int(num(last, 0))) else 0.0
    total = cc + fed + wt + ahv + uk_rent
    lines = [
        _line("Pensions (all taxed in Switzerland)", pchf, ", ".join(f"{x['name']} {f0(x['chf_today'])}" for x in pens) or "none"),
        _line("Investment income", inv_chf, ""),
        _line("Taxable income, canton", tc, f"{f0(inc)} − {f0(SO_INS_DED)} insurance deduction"),
        *([_line("Foreign rental income (not taxed here, counts for the rate)", rent, ", ".join(o["item"] for o in other))] if rent else []),
        _line("Simple cantonal tax", simple, f"1.9 × Solothurn tariff on (income ÷ 1.9)" + (f": rate {rate_c:.2%} of {f0(tc + rent)} incl. the rent, applied to {f0(tc)}" if rent else f" on {f0(tc / SO_SPLIT)}")),
        _line("Canton + commune + church income tax", cc, f"{f0(simple)} × {mult:.0%} + CHF 60 personal tax", True),
        _line("Taxable income, federal", tf, f"{f0(inc)} − {f0(FED_INS_DED)} insurance − {f0(mar)} married deduction"),
        _line("Federal income tax", fed, "married tariff 2026: 1% from CHF 29,700 rising to 13%" + (f"; rate {rate_f:.2%} of {f0(tf + rent)} incl. the rent, applied to {f0(tf)}" if rent else ""), True),
        _line("Taxable wealth", tw, f"capital {f0(taxable_capital)} − {f0(free)} tax-free (Locked Account excluded until paid out)"),
        _line("Wealth tax", wt, f"Solothurn wealth tariff {f0(wsimple)} × {mult:.0%}", True),
        _line("AHV contributions (non-employed)", ahv, f"until {int(num(last, 0))}" if not blank(last) else "none set", True),
        *uk_lines,
        _line("Total Swiss tax and contributions", total, "CHF", True),
    ]
    parts = [{"name": "Income tax (canton, commune)", "chf": cc}, {"name": "Federal income tax", "chf": fed},
             {"name": "Wealth tax", "chf": wt}, {"name": "AHV contributions", "chf": ahv},
             {"name": "UK tax on the rent", "chf": uk_rent}]
    return {"ccy": "CHF", "total": total, "total_chf": total, "parts": parts, "sections": [{"title": "Household", "lines": lines}]}


def tax_gr(y, pens, inv_chf, fx, st, persons, names):
    e = fx["EUR"]
    flat = str(st.get("GR_Flat_Tax_Regime", "Yes")).strip().lower() in ("yes", "y", "1", "true", "ja")
    foreign = [x for x in pens if x["currency"] != "EUR"]
    fp = sum(x["chf_today"] for x in foreign) / e
    fi = inv_chf / e
    lines = [_line("Foreign pensions", fp, ", ".join(x["name"] for x in foreign) or "none"),
             _line("Investment income (foreign)", fi, f"CHF {f0(inv_chf)} ÷ {e:.4f}")]
    if flat:
        t7 = (fp + fi) * GR_FLAT
        lines.append(_line("7% flat tax on foreign income", t7, "Article 5B: all foreign income at 7% for up to 15 years", True))
        parts = [{"name": "7% flat tax on foreign income", "chf": t7 * e}]
    else:
        t7 = 0.0
        parts = []
    gtot = 0.0
    for p in (1, 2):
        mine = [x for x in pens if _who(x, persons) == p]
        base = sum(x["amount"] for x in mine if x["currency"] == "EUR")
        if not flat:
            base += sum(x["chf_today"] for x in mine if x["currency"] != "EUR") / e
            base += fi * (num(st["Person1_Capital_Share_pct"], 50) / 100 if p == 1 else 1 - num(st["Person1_Capital_Share_pct"], 50) / 100)
        if base <= 0:
            continue
        red = max(0.0, GR_PENSION_REDUCTION - 20 * max(0.0, base - 12000) / 1000)
        t = max(0.0, ladder(base, GR_SCALE) - red)
        gtot += t
        lines.append(_line(f"{names[p]}: {'Greek pension' if flat else 'income'} on the scale", base,
                           "9% to €10,000, 20%, 26%, 34%, 39% to €60,000, 44% above"))
        lines.append(_line(f"{names[p]}: tax after the pension reduction", t, f"scale {f0(ladder(base, GR_SCALE))} − reduction {f0(red)}", True))
    parts.append({"name": "Greek income tax (scale)", "chf": gtot * e})
    total = t7 + gtot
    lines.append(_line("Total Greek income tax", total, "EUR", True))
    return {"ccy": "EUR", "total": total, "total_chf": total * e, "parts": parts, "sections": [{"title": "Household", "lines": lines}]}


def _pct(v):
    return f"{v * 100:.2f}".rstrip("0").rstrip(".") + "%"


def _ladder_text(steps, unit):
    return "; ".join(f"{_pct(r)} from {unit} {f0(lo)}" for lo, r in steps)


RULES = {   # the tax rules used, as shown on the dashboard
    "uk": [["Personal allowance", f"£{f0(UK['pa'])} per person, reduced by £1 per £2 of income above £{f0(UK['pa_taper_from'])}"],
           ["Income tax", f"20% on the first £{f0(UK['basic_band'])} of taxable income, 40% up to £{f0(UK['higher_to'])}, 45% above"],
           ["Foreign pensions (Swiss, Greek)", f"{_pct(UK['foreign_pension_share'])} taxable"],
           ["Dividends", f"£{f0(UK['div_allow'])} allowance, then 10.75% (basic band), 35.75% (higher), 39.35% (additional)"],
           ["Capital gains", f"£{f0(UK['cgt_exempt'])} exempt per person, then 18% (basic band) / 24%"],
           ["Source", "gov.uk rates and allowances 2026/27"]],
    "ch": [["Solothurn income tariff (basic)", _ladder_text(SO_INCOME[1:], "CHF") + f"; from CHF {f0(SO_FLAT_FROM)}: {_pct(SO_FLAT)} of all"],
           ["Married couples", f"{SO_SPLIT} × tax on (income ÷ {SO_SPLIT})"],
           ["Canton multiplier", _pct(SO_CANTON)], ["Personal tax", f"CHF {SO_PERSONAL}"],
           ["Insurance deduction", f"canton CHF {f0(SO_INS_DED)}, federal CHF {f0(FED_INS_DED)} (married)"],
           ["Federal tax, married", _ladder_text(FED_MARRIED, "CHF") + f"; above CHF {f0(FED_FLAT_FROM)}: {_pct(FED_FLAT)} of all"],
           ["Solothurn wealth tariff (basic)", "; ".join(f"{r * 1000:.2f}‰ from CHF {f0(lo)}" for lo, r in SO_WEALTH)],
           ["Source", "Kanton Solothurn Steuertarife 2026 (StVO Nr. 20), ESTV federal tariff 2026"]],
    "gr": [["Foreign income (Art. 5B)", f"{_pct(GR_FLAT)} flat on all foreign income for up to 15 years"],
           ["Greek income scale", _ladder_text(GR_SCALE, "€")],
           ["Pension tax reduction", f"€{GR_PENSION_REDUCTION} per person, less €20 per €1,000 above €12,000"],
           ["Source", "Greek income tax code, scale from 1.1.2026 (Law 5246/2025)"]],
}


def save_amounts(path, changes):
    """Write new amounts (column D) of expense lines into the scenario sheets. changes: [{sheet, row, amount}].
    Keeps the previous file as 'Cost of Living.before_last_save.xlsx'. Returns the number of cells written."""
    import math
    import shutil
    if not isinstance(changes, list) or not changes or len(changes) > 500:
        raise ValueError("nothing to save")
    wb = load_workbook(path)
    todo = []
    dates = []
    for ch in changes:
        sheet, row, amount = str(ch.get("sheet", "")), ch.get("row"), ch.get("amount")
        if sheet not in wb.sheetnames or not sheet.lower().startswith("scenario"):
            raise ValueError(f"unknown sheet {sheet!r}")
        if not isinstance(row, int) or not 2 <= row <= wb[sheet].max_row:
            raise ValueError(f"{sheet}: bad row {row!r}")
        if "ends" in ch:                          # the 'Ends on' date of a group line (blank = no end)
            ws = wb[sheet]
            if blank(ws.cell(row, 1).value) or not blank(ws.cell(row, 3).value):
                raise ValueError(f"{sheet} row {row} is not a group line (the sheet may have changed: reload)")
            d = _end_date(ch["ends"]) if ch["ends"] else None
            if ch["ends"] and not d:
                raise ValueError(f"{sheet}: bad date {ch['ends']!r}")
            hdr = next((r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip() == "Item"), None)
            col = next((c for c in range(1, ws.max_column + 1) if hdr and
                        str(ws.cell(hdr, c).value or "").strip().lower().startswith(("ends", "end date", "until"))), 11)
            dates.append((ws, row, col, d))
            continue
        if not isinstance(amount, (int, float)) or not math.isfinite(amount) or not 0 <= amount <= 10_000_000:
            raise ValueError(f"{sheet} row {row}: bad amount {amount!r}")
        ws = wb[sheet]
        if str(ws.cell(row, 1).value or "").strip().lower().startswith("contingency") and ws.cell(row, 3).value is None \
                and isinstance(ws.cell(row, 4).value, (int, float)):           # the contingency % (stored as a fraction)
            if not 0 <= amount <= 1:
                raise ValueError(f"{sheet}: contingency must be between 0% and 100%")
            todo.append((ws, row, round(float(amount), 4)))
            continue
        if str(ws.cell(row, 3).value or "").strip().upper() not in ("CHF", "EUR", "GBP") or \
                not (ws.cell(row, 4).value is None or isinstance(ws.cell(row, 4).value, (int, float))):
            raise ValueError(f"{sheet} row {row} is not an expense line (the sheet may have changed: reload)")
        todo.append((ws, row, int(amount) if float(amount).is_integer() else round(float(amount), 2)))
    shutil.copyfile(path, path.with_name(path.stem + ".before_last_save" + path.suffix))
    for ws, row, v in todo:
        ws.cell(row, 4).value = v
    import datetime as dt
    for ws, row, col, d in dates:
        c = ws.cell(row, col)
        c.value = dt.datetime(d.year, d.month, d.day) if d else None
        c.number_format = "DD.MM.YYYY"
    wb.save(path)
    return len(todo) + len(dates)


# ------------------------------------------------------------------ main
def load(path, pension=None, overrides=None):
    """overrides: {(sheet, row): amount} – amounts changed on screen but not saved (preview)."""
    if not path.exists():
        return {"found": False, "file": path.name}
    wb = load_workbook(path)
    wbv = load_workbook(path, data_only=True)
    scen = _scenarios(wb, wbv, path, overrides)
    st, persons = _tax_settings(wbv)
    fx = dict((pension or {}).get("plan_fx") or {"CHF": 1.0, "EUR": 0.93, "GBP": 1.07})
    fx_src = (pension or {}).get("plan_fx_source") or {}
    for s in scen:
        sub = 0.0
        for g in s["groups"]:
            for it in g["items"]:
                it["own"] = it["amount"] * it["times"]
                it["chf"] = it["own"] * fx.get(it["currency"], 1.0)
            g["chf"] = sum(it["chf"] for it in g["items"])
            sub += g["chf"]
        for o in s["income"]:
            o["chf"] = o["amount"] * o["times"] * fx.get(o["currency"], 1.0)
        s["other_income_chf"] = sum(o["chf"] for o in s["income"])
        s["subtotal_chf"] = sub
        s["contingency_chf"] = sub * s["contingency_pct"] / 100
        s["expenses_chf"] = sub + s["contingency_chf"]
        ends = {}                                  # expenses that stop: date -> CHF a year (with the contingency)
        for g in s["groups"]:
            for it in g["items"]:
                if it.get("ends"):
                    e = ends.setdefault(it["ends"], {"date": it["ends"], "chf": 0.0, "what": []})
                    e["chf"] += it["chf"] * (1 + s["contingency_pct"] / 100)
                    w = g["name"] if g.get("ends") == it["ends"] else it["item"]
                    if w not in e["what"]:
                        e["what"].append(w)
        s["ending"] = [ends[k] for k in sorted(ends)]
        s["added"] = sum(1 for g in s["groups"] for it in g["items"] if it["status"] == "added")
        s["changed"] = sum(1 for g in s["groups"] for it in g["items"] if it["status"] == "changed")

    out = {"found": True, "file": path.name, "fx": fx, "fx_source": fx_src, "scenarios": scen, "settings": st,
           "persons": persons, "periods": [], "tax_ok": bool(pension), "rules": RULES}
    if not pension:
        out["note"] = "No pension plan loaded: taxes need the pensions and capital from it."
        return out
    pens_all = [p for p in pension.get("pensions", []) if p.get("amount")]
    names = _names(pens_all)
    out["person_names"] = names
    out["pensions"] = [{"name": p["name"], "currency": p["currency"], "amount": p["amount"], "chf": p["chf_today"],
                        "start": str(p["start"])[:10] if p.get("start") else None, "person": names[_who(p, persons)]} for p in pens_all]
    Z = pension.get("scenario") or {}
    managed = sum((Z.get("managed") or {}).values())
    reserve = Z.get("reserve") or 0.0
    locked = (Z.get("locked") or {}).get("value") or 0.0
    taxable = managed + reserve
    inv = taxable * num(st["Investment_Income_pct"], 1.5) / 100
    first = (pension.get("start_year") or 2026) + 1
    starts = sorted({first} | {_year(p["start"]) for p in pens_all if _year(p.get("start")) and _year(p["start"]) > first})
    periods = []
    for i, y in enumerate(starts):
        nxt = starts[i + 1] if i + 1 < len(starts) else None
        periods.append({"year": y, "label": f"{y}–{nxt - 1}" if nxt and nxt - 1 > y else (str(y) if nxt else f"from {y}")})
    out["periods"] = periods
    out["capital"] = {"managed": managed, "reserve": reserve, "locked": locked, "taxable": taxable, "investment_income": inv,
                      "from_year": Z.get("from_year")}
    out["plan_spending"] = (pension.get("settings") or {}).get("Annual_Spending_Plan")
    for s in scen:
        s["by_period"] = []
        for per in periods:
            y = per["year"]
            pens = [p for p in pens_all if _paid(p, y)]
            if s["where"] == "uk":
                t = tax_uk(y, pens, inv, s["expenses_chf"], fx, st, persons, names)
            elif s["where"] == "ch":
                t = tax_ch(y, pens, inv, taxable, st, s["income"], names, fx)
            elif s["where"] == "gr":
                t = tax_gr(y, pens, inv, fx, st, persons, names)
            else:
                t = {"ccy": "CHF", "total": 0, "total_chf": 0, "parts": [], "sections": [], "note": "no tax rules for this sheet"}
            pchf = sum(p["chf_today"] for p in pens)
            gross = s["expenses_chf"] + t["total_chf"]
            oth = s["other_income_chf"]
            s["by_period"].append({"year": y, "label": per["label"], "tax": t, "pensions_chf": pchf,
                                   "pensions": [{"name": p["name"], "chf": p["chf_today"]} for p in pens],
                                   "other_income_chf": oth, "gross_chf": gross, "from_capital_chf": gross - pchf - oth})
    return out
