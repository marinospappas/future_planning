#!/usr/bin/env python3
"""
Pension planning and expense tracking dashboard.

    python scripts\\finance_dashboard.py                start and open http://localhost:8060
    python scripts\\finance_dashboard.py --port 8070    another port
    python scripts\\finance_dashboard.py --no-browser   do not open the browser

Leave the window open while you use it; stop it with Ctrl+C.

- Reads the spreadsheets in data/dev (example numbers) or data/prod (your numbers) every time you
  press Reload, so edit in Excel, save, and reload.
- The Dev/Prod switch is in the top bar. Prod asks for the password set with
  python scripts\\set_prod_password.py  (stored only as a hash in auth/prod_auth.json).
- It answers only on this computer (127.0.0.1) and only reads the files; it never changes them.

Needs:  pip install pandas openpyxl
"""
import argparse
import datetime as dt
import json
import sys
import threading
import traceback
import webbrowser
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import auth  # noqa: E402
from common.paths import ROOT, WEB, expense_files, pension_file  # noqa: E402
from common.sheets import SheetError, clean  # noqa: E402

COOKIE = "ppt_session"


def build(env, year=None):
    """Everything the page needs for one data area."""
    out = {"env": env, "root": str(ROOT), "pension": None, "expenses": None, "errors": {}}
    try:
        from expenses import model as em
        from pension import model as pm
    except ImportError as e:
        out["errors"]["setup"] = f"Missing Python package: {e}. Run: pip install pandas openpyxl"
        return out
    files = expense_files(env)
    loaded = {}
    for y, p in files.items():
        try:
            loaded[y] = em.load(p)
        except SheetError as e:
            out["errors"][f"expenses {y}"] = str(e)
        except Exception as e:  # a broken file should not stop the rest
            out["errors"][f"expenses {y}"] = f"{p.name}: {e}"
    if loaded:
        pick = year if year in loaded else max(loaded)
        out["expenses"] = loaded[pick]
        out["expense_years"] = sorted(loaded)
    elif not files:
        out["errors"]["expenses"] = f"No expenses_<year>.xlsx in data/{env}/expenses"
    try:
        out["pension"] = pm.load(pension_file(env), loaded)
    except SheetError as e:
        out["errors"]["pension"] = str(e)
    except Exception as e:
        out["errors"]["pension"] = f"{pension_file(env).name}: {e}"
        traceback.print_exc()
    out["overview"] = overview(out)
    try:
        from common import fx
        out["fx_rates"] = fx.summary()
    except Exception as e:
        out["fx_rates"] = {"found": False, "error": str(e)}
    this_year = loaded.get(dt.date.today().year)
    out["current_month"] = this_year.get("current") if this_year else None
    out["actions"] = actions(out)
    out["freshness"] = freshness(out, this_year or (loaded[max(loaded)] if loaded else None))
    return clean(out)


def _chf(v):
    return f"CHF {abs(v):,.0f}".replace(",", "'")


def actions(d):
    """Things to act on: pension refill and checks, expense categories furthest over budget.
    level: 'bad' (needs action), 'warn' (watch), 'info' (planned step)."""
    out, p, e = [], d.get("pension"), d.get("expenses")
    if p:
        st, rf = p.get("status") or {}, p.get("refill") or {}
        if st and not st.get("on_track"):
            out.append({"level": "bad", "area": "pension",
                        "text": f"Capital below what the plan needs at end of {st['year']}: take "
                                f"{_chf(st['adjust_next'])} less next year to get back on plan"})
        for x in rf.get("steps", []):
            out.append({"level": "info", "area": "pension",
                        "text": f"Refill: sell {_chf(x['amount'])} of {x['sell'].lower()} into {x['to'].lower()} ({x['why']})"})
        if rf and not rf.get("floor_ok", True):
            out.append({"level": "bad", "area": "pension",
                        "text": f"Cash and bonds below the safety floor of {_chf(rf['safety_floor'])} even after the refill"})
        ck = (p.get("checks") or [])[-1:] 
        for c in ck:
            y = c["year"]
            if c.get("short_holdings"):
                out.append({"level": "bad", "area": "pension",
                            "text": f"{y}: {c['short_holdings']} sale(s) held less than {p['settings']['Min_Holding_Months']:.0f} months"})
            if c.get("gains_limit"):
                share = c["gains"] / c["gains_limit"]
                if share > 1:
                    out.append({"level": "bad", "area": "pension",
                                "text": f"{y}: gains {_chf(c['gains'])} are over the limit of {_chf(c['gains_limit'])}"})
                elif share >= 0.75:
                    out.append({"level": "warn", "area": "pension",
                                "text": f"{y}: gains at {share:.0%} of the limit ({_chf(c['gains'])} of {_chf(c['gains_limit'])})"})
            if c.get("turnover_ok") is False:
                out.append({"level": "bad", "area": "pension",
                            "text": f"{y}: turnover {_chf(c['turnover'])} is over {_chf(c['turnover_limit'])}"})
    if e:
        t = e["total"]
        over = sorted((c for c in e["categories"] if c["status_ytd"] == "over" and c["diff_ytd"] > 0),
                      key=lambda c: c["diff_ytd"], reverse=True)[:3]
        for c in over:
            out.append({"level": "warn", "area": "expenses",
                        "text": f"{c['category']}: {_chf(c['diff_ytd'])} over budget so far in {e['year']} "
                                f"({c['actual_ytd'] / c['budget_ytd'] - 1:+.0%})" if c["budget_ytd"] else
                                f"{c['category']}: {_chf(c['diff_ytd'])} spent with no budget"})
        if e["closed_name"] and t["forecast_vs_budget"] > 0 and t["status_ytd"] == "over":
            out.append({"level": "warn", "area": "expenses",
                        "text": f"At this rate {e['year']} ends {_chf(t['forecast_vs_budget'])} over budget"})
    return out


def freshness(d, e_latest):
    """When each input was last updated, and whether it looks out of date."""
    today = dt.date.today()
    out = []
    if e_latest:
        last = e_latest.get("last_entry")
        if last is None:
            out.append({"what": "Expenses", "date": None, "ok": False, "text": f"No expenses entered in {e_latest['file']}"})
        else:
            age = (today - last).days
            ok = age <= 21 or e_latest["year"] < today.year
            out.append({"what": "Expenses", "date": last, "ok": ok,
                        "text": f"last entry {age} days ago" if age >= 0 else "last entry is dated in the future",
                        "file": e_latest["file"]})
    p = d.get("pension")
    if p:
        expected = today.year - 1 if today.month >= 2 else today.year - 2   # year-end values due by end of January
        ly = p["latest_year"]
        out.append({"what": "Capital (year end)", "date": f"end of {ly}", "ok": ly >= expected,
                    "text": "up to date" if ly >= expected else f"end of {expected} values not entered yet"})
    r = d.get("fx_rates") or {}
    if r.get("found") and r.get("pairs"):
        last = r["pairs"][0]["date"]
        age = (today - last).days
        out.append({"what": "Exchange rates", "date": last, "ok": age <= 4,
                    "text": f"{age} days old" + ("" if age <= 4 else " - run step 8 (download_currencies.py) in the markets dashboard")})
    else:
        out.append({"what": "Exchange rates", "date": None, "ok": False, "text": "rates file not found"})
    return out


def overview(d):
    """The top-level verdict from the two dashboards."""
    p, e = d.get("pension"), d.get("expenses")
    items = []
    if p and p.get("status"):
        st = p["status"]
        items.append({"area": "pension", "ok": st["on_track"],
                      "text": ("On track" if st["on_track"] else "Not on track") + f" at end of {st['year']}",
                      "amount": st["surplus"]})
    if e:
        t = e["total"]
        ok = t["status_ytd"] != "over" if t["status_ytd"] else True
        items.append({"area": "expenses", "ok": ok,
                      "text": f"Spending {t['status_ytd'] or 'no months closed yet'}"
                              + (f" to end of {e['closed_name']} {e['year']}" if e["closed_name"] else ""),
                      "amount": -t["diff_ytd"]})
    ok = all(i["ok"] for i in items) if items else None
    return {"ok": ok, "items": items}


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _send(self, body, ctype="application/json; charset=utf-8", code=200, cookie=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        if cookie is not None:
            self.send_header("Set-Cookie", cookie)
        self.end_headers()
        self.wfile.write(body)

    def _local(self):
        return (self.headers.get("Host") or "").split(":")[0] in ("localhost", "127.0.0.1")

    def _token(self):
        c = SimpleCookie(self.headers.get("Cookie") or "")
        return c[COOKIE].value if COOKIE in c else None

    def do_GET(self):
        if not self._local():
            return self._send({"error": "local only"}, code=403)
        u = urlparse(self.path)
        q = parse_qs(u.query)
        if u.path in ("/", "/index.html"):
            page = WEB / "index.html"
            return self._send(page.read_bytes(), "text/html; charset=utf-8")
        if u.path == "/api/status":
            return self._send({"prod_password_set": auth.password_set(), "prod_unlocked": auth.valid(self._token())})
        if u.path == "/api/data":
            env = (q.get("env") or ["dev"])[0]
            if env not in ("dev", "prod"):
                return self._send({"error": "unknown data area"}, code=400)
            if env == "prod" and not auth.valid(self._token()):
                return self._send({"error": "locked", "password_set": auth.password_set()}, code=401)
            year = (q.get("year") or [None])[0]
            try:
                return self._send(build(env, int(year) if year and year.isdigit() else None))
            except Exception as e:
                traceback.print_exc()
                return self._send({"error": str(e)}, code=500)
        self._send({"error": "not found"}, code=404)

    def do_POST(self):
        if not self._local() or self.headers.get("X-Dashboard") != "1":
            return self._send({"error": "refused"}, code=403)
        n = min(int(self.headers.get("Content-Length") or 0), 10_000)
        try:
            body = json.loads(self.rfile.read(n) or b"{}")
        except ValueError:
            body = {}
        if self.path == "/api/login":
            if not auth.password_set():
                return self._send({"ok": False, "error": "No prod password yet. Run: python scripts\\set_prod_password.py"}, code=400)
            token = auth.check_password(str(body.get("password", "")))
            if not token:
                return self._send({"ok": False, "error": "Wrong password"}, code=401)
            return self._send({"ok": True}, cookie=f"{COOKIE}={token}; HttpOnly; SameSite=Strict; Path=/")
        if self.path == "/api/logout":
            auth.logout(self._token())
            return self._send({"ok": True}, cookie=f"{COOKIE}=; Max-Age=0; HttpOnly; SameSite=Strict; Path=/")
        self._send({"error": "not found"}, code=404)


def main():
    ap = argparse.ArgumentParser(description="Pension planning and expense tracking dashboard.")
    ap.add_argument("--port", type=int, default=8060)
    ap.add_argument("--no-browser", action="store_true")
    a = ap.parse_args()
    srv = ThreadingHTTPServer(("127.0.0.1", a.port), Handler)
    url = f"http://localhost:{a.port}/"
    print(f"Dashboard running at {url}   (Ctrl+C to stop)")
    print(f"Project folder: {ROOT}")
    if not auth.password_set():
        print("Prod is not set up yet: run  python scripts\\set_prod_password.py  to choose its password.")
    if not a.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
    finally:
        srv.server_close()


if __name__ == "__main__":
    main()
