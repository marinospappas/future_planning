"""Reading the input spreadsheets (.xlsx). Needs pandas and openpyxl:  pip install pandas openpyxl"""
import datetime as dt
import math

import pandas as pd


class SheetError(Exception):
    """A problem in one of the spreadsheets, explained in words the dashboard can show."""


_NO_RESULTS = {}


def formulas_without_results(path, sheet):
    """Cells of a sheet holding a formula but no stored result. A file saved by a script (openpyxl)
    has none until Excel recalculates it, and every such cell would read as empty."""
    import re
    import zipfile
    try:
        key = (str(path), path.stat().st_mtime_ns)
    except OSError:
        return []
    if key not in _NO_RESULTS:
        found = {}
        try:
            with zipfile.ZipFile(path) as z:
                wb = z.read("xl/workbook.xml").decode("utf-8")
                rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
                for m in re.finditer(r'<sheet\b[^>]*>', wb):
                    name = re.search(r'\bname="([^"]*)"', m.group(0))
                    rid = re.search(r'\br:id="([^"]+)"', m.group(0))
                    t = rid and re.search(r'<Relationship\b[^>]*\bId="%s"[^>]*>' % re.escape(rid.group(1)), rels)
                    tgt = t and re.search(r'\bTarget="([^"]+)"', t.group(0))
                    if not (name and tgt):
                        continue
                    part = tgt.group(1).lstrip("/")
                    part = part if part.startswith("xl/") else "xl/" + part
                    xml = z.read(part).decode("utf-8")
                    bad = [c.group(1) for c in re.finditer(r'<c\b([^>]*)>((?:(?!</c>).)*?<f[ >/](?:(?!</c>).)*)</c>', xml, re.S)
                           if 't="str"' not in c.group(1) and not re.search(r"<v>[^<]+</v>", c.group(2))]
                    if bad:
                        import html
                        found[html.unescape(name.group(1))] = [re.search(r'\br="([^"]+)"', b).group(1) for b in bad]
        except (KeyError, zipfile.BadZipFile, OSError):
            pass
        _NO_RESULTS.clear()
        _NO_RESULTS[key] = found
    return _NO_RESULTS[key].get(sheet, [])


def read_sheet(path, sheet, required):
    """One sheet as a DataFrame with the column names stripped; checks the required columns exist."""
    try:
        df = pd.read_excel(path, sheet_name=sheet, engine="openpyxl")
    except FileNotFoundError:
        raise SheetError(f"{path.name} not found in {path.parent}")
    except ValueError as e:
        if "Worksheet" in str(e) or "not found" in str(e):
            raise SheetError(f"{path.name}: the sheet '{sheet}' is missing")
        raise SheetError(f"{path.name}: {e}")
    except PermissionError:
        raise SheetError(f"{path.name} is locked; close it in Excel and reload")
    if df.isna().any().any():
        bad = formulas_without_results(path, sheet)
        if bad:
            raise SheetError(f"{path.name}, sheet '{sheet}': {len(bad)} formula cell(s) ({', '.join(bad[:4])}"
                             f"{'…' if len(bad) > 4 else ''}) have no result stored - the file was last saved by a "
                             f"script. Open it in Excel, save it, close it and reload.")
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise SheetError(f"{path.name}, sheet '{sheet}': missing column(s) {', '.join(missing)}")
    return df.dropna(how="all")


def read_settings(path, sheet="Settings"):
    """The Setting | Value sheet as a dict."""
    df = read_sheet(path, sheet, ["Setting", "Value"])
    out = {}
    for k, v in zip(df["Setting"], df["Value"]):
        if isinstance(k, str) and k.strip():
            out[k.strip()] = v
    return out


def num(x, default=0.0):
    """A cell as a float; blanks and text become the default."""
    if x is None:
        return default
    if isinstance(x, (int, float)):
        return default if isinstance(x, float) and math.isnan(x) else float(x)
    try:
        return float(str(x).replace("'", "").replace(",", "").strip())
    except ValueError:
        return default


def blank(x):
    if x is None or x is pd.NaT or (isinstance(x, float) and math.isnan(x)):
        return True
    return isinstance(x, str) and not x.strip()


def to_date(x):
    if blank(x):
        return None
    if isinstance(x, dt.datetime):
        return x.date()
    if isinstance(x, dt.date):
        return x
    if isinstance(x, str) and len(x.strip()) >= 10 and x.strip()[4] == "-":   # 2027-07-01: year first, never day first
        try:
            return dt.date.fromisoformat(x.strip()[:10])
        except ValueError:
            pass
    try:
        return pd.to_datetime(x, dayfirst=True).date()
    except (ValueError, TypeError):
        return None


def clean(obj):
    """Make results JSON-safe: NaN -> None, numpy numbers -> float, dates -> text."""
    if isinstance(obj, dict):
        return {str(k): clean(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [clean(v) for v in obj]
    if isinstance(obj, float):
        if math.isnan(obj) or math.isinf(obj):
            return None
        return round(obj, 6) if abs(obj) < 100 else round(obj, 2)   # keep exchange rates exact, amounts to cents
    if hasattr(obj, "item"):
        return clean(obj.item())
    if isinstance(obj, (dt.date, dt.datetime)):
        return obj.isoformat()[:10]
    return obj
