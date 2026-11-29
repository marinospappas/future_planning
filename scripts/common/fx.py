"""
Exchange rates for the expense tracker, taken from the markets project (index_analysis):

    C:\\Users\\marin\\PyCharmMiscProject\\index_analysis\\data\\fx_closes.csv
    (written by download_currencies.py - daily step 8 in the markets dashboard)

Columns used: Date, EURCHF (francs per euro), GBPCHF (francs per pound).
Each expense uses the rate of its own date, or of the last trading day before it.

The location is the setting "fx_file" in config/settings.json (created with this default by
make_example_data.py; edit it to point elsewhere). The environment variable PPT_FX_FILE overrides it.
If the file is missing, the dashboard falls back to the EUR_CHF / GBP_CHF rates in each expense
workbook's Settings sheet and says so.
"""
import json
import os
from pathlib import Path

import pandas as pd

from .paths import CONFIG

DEFAULT_FX_FILE = Path(r"C:\Users\marin\PyCharmMiscProject\index_analysis\data\fx_closes.csv")
PAIRS = {"EUR": "EURCHF", "GBP": "GBPCHF"}
_cache = {"key": None, "df": None}


SETTINGS_FILE = CONFIG / "settings.json"


def write_default_settings():
    """config/settings.json with the default rates file, if it does not exist yet."""
    if not SETTINGS_FILE.exists():
        CONFIG.mkdir(parents=True, exist_ok=True)
        SETTINGS_FILE.write_text(json.dumps({"fx_file": str(DEFAULT_FX_FILE)}, indent=2), encoding="utf-8")
        return True
    return False


def fx_file():
    if os.environ.get("PPT_FX_FILE"):
        return Path(os.environ["PPT_FX_FILE"])
    cfg = SETTINGS_FILE
    if cfg.exists():
        try:
            p = json.loads(cfg.read_text(encoding="utf-8")).get("fx_file")
            if p:
                return Path(p)
        except (ValueError, OSError):
            pass
    return DEFAULT_FX_FILE


def rates():
    """The daily rates as a DataFrame indexed by date (read again only when the file changes); None if missing."""
    p = fx_file()
    try:
        key = (str(p), p.stat().st_mtime)
    except OSError:
        return None
    if _cache["key"] != key:
        df = pd.read_csv(p)
        df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
        df = df.dropna(subset=["Date"]).set_index("Date").sort_index()
        df = df[[c for c in PAIRS.values() if c in df.columns]].apply(pd.to_numeric, errors="coerce")
        _cache.update(key=key, df=df)
    return _cache["df"]


class Converter:
    """Converts EUR and GBP amounts to CHF at the rate of the expense date, with fallback rates."""

    def __init__(self, fallback):
        self.fallback = fallback                 # {"EUR": 0.95, "GBP": 1.10}
        self.df = None
        self.error = None
        try:
            self.df = rates()
        except Exception as e:                   # a broken file must not stop the tracker
            self.error = str(e)
        self.used = {"file": 0, "fallback": 0, "after_last": 0}

    def chf(self, amount, ccy, date):
        col = PAIRS[ccy]
        if self.df is not None and col in self.df.columns:
            s = self.df[col].dropna()
            ts = pd.Timestamp(date)
            s = s[s.index <= ts]
            if len(s):
                if ts > self.df.index[-1]:
                    self.used["after_last"] += 1
                self.used["file"] += 1
                return amount * float(s.iloc[-1])
        self.used["fallback"] += 1
        return amount * self.fallback[ccy]

    def info(self):
        df = self.df
        return {"file": str(fx_file()), "found": df is not None, "error": self.error,
                "pairs": [c for c in PAIRS.values() if df is not None and c in df.columns],
                "first": None if df is None or df.empty else df.index[0].date(),
                "last": None if df is None or df.empty else df.index[-1].date(),
                "used": self.used, "fallback": self.fallback}


def summary(days=365):
    """Latest CHF/EUR (euros per franc) and GBP/CHF (francs per pound) for the overview, with recent history."""
    try:
        df = rates()
    except Exception as e:
        return {"found": False, "error": str(e), "file": str(fx_file())}
    if df is None or df.empty:
        return {"found": False, "file": str(fx_file())}
    out = {"found": True, "file": str(fx_file()), "pairs": []}
    for key, col, label, unit, inv in (("CHFEUR", "EURCHF", "CHF / EUR", "EUR per CHF", True),
                                       ("GBPCHF", "GBPCHF", "GBP / CHF", "CHF per GBP", False)):
        if col not in df.columns:
            continue
        sr = df[col].dropna()
        if sr.empty:
            continue
        if inv:
            sr = 1 / sr
        last_d = sr.index[-1]

        def ago(n):
            past = sr[sr.index <= last_d - pd.Timedelta(days=n)]
            return float(past.iloc[-1]) if len(past) else None

        hist = sr[sr.index > last_d - pd.Timedelta(days=days)]
        out["pairs"].append({"key": key, "label": label, "unit": unit, "last": float(sr.iloc[-1]),
                             "date": last_d.date(), "w1": ago(7), "m1": ago(30), "y1": ago(365),
                             "avg": float(hist.mean()), "hi": float(hist.max()), "lo": float(hist.min()),
                             "hist": [[d.date(), float(v)] for d, v in hist.items()]})
    return out


def average_rate(ccy, days=365):
    """Average CHF per unit of the currency over the last `days` days of the rates file, or None."""
    if ccy == "CHF":
        return 1.0
    try:
        df = rates()
    except Exception:
        return None
    col = PAIRS.get(ccy)
    if df is None or col not in df.columns:
        return None
    s = df[col].dropna()
    if s.empty:
        return None
    s = s[s.index > s.index[-1] - pd.Timedelta(days=days)]
    return float(s.mean())
