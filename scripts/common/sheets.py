"""Reading the input spreadsheets (.xlsx). Needs pandas and openpyxl:  pip install pandas openpyxl"""
import datetime as dt
import math

import pandas as pd


class SheetError(Exception):
    """A problem in one of the spreadsheets, explained in words the dashboard can show."""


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
