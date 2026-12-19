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
- It answers only on this computer (127.0.0.1). The pages only read the files; the command pane on
  the left runs the project's own scripts (only those listed in COMMANDS below, one at a time, with
  live output). Commands on prod data need the prod password to be unlocked first.

Needs:  pip install pandas openpyxl
"""
import argparse
import datetime as dt
import os
import subprocess
import time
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
from common.paths import ROOT, WEB, cost_file, expense_files, pension_file  # noqa: E402
from common.sheets import SheetError, clean  # noqa: E402

COOKIE = "ppt_session"
SCRIPTS = Path(__file__).resolve().parent
LAST_RUNS = ROOT / "config" / "last_runs.json"
CHOICE = ROOT / "config" / "forecast_choice.json"
# {"dev": {"choice": "Scenario 2 CH", "then": "Scenario 1 UK", "switch": "2031-12-31"}, "prod": ...}
# choice: the scenario the plan follows; then (optional): the one it switches to after the date "switch"
# (the last day of the first one). An older file with just a name per data area still works.


def load_choice():
    try:
        return json.loads(CHOICE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def choice_of(env):
    c = load_choice().get(env)
    if isinstance(c, str):
        c = {"choice": c}
    c = c if isinstance(c, dict) else {}
    return {"choice": c.get("choice"), "then": c.get("then"), "switch": c.get("switch")}


def save_choice(env, name=None, then=False, switch=None):
    """name: the scenario the plan follows (None = Settings). then=False leaves the switch as it is;
    then=None removes it; then=<name> with switch=<YYYY-MM-DD> sets it."""
    c = load_choice()
    cur = choice_of(env)
    if then is False:
        cur["choice"] = name or None
        if not name:
            cur["then"] = cur["switch"] = None
    else:
        cur["then"], cur["switch"] = (then, switch) if then else (None, None)
    if cur["then"] and cur["then"] == cur["choice"]:
        cur["then"] = cur["switch"] = None
    if cur["choice"]:
        c[env] = {k: v for k, v in cur.items() if v}
    else:
        c.pop(env, None)
    CHOICE.parent.mkdir(parents=True, exist_ok=True)
    CHOICE.write_text(json.dumps(c, indent=1), encoding="utf-8")

# ---------------------------------------------------------------- the commands of the pane
# id, group, title, help, arguments (after "python scripts\"), uses the data area {env}, confirm, runnable
COMMANDS = [
    ("upgrade", "Workbook", "Upgrade the pension workbook",
     "Adds what newer versions need (sheets, columns, settings) and keeps your entries. Backup first.",
     ["upgrade_workbook.py", "--env", "{env}"], True, False, True),
    ("freeze", "Start & year end", "Freeze the start",
     "When the pension starts: writes the start state (the plan's split of the Start sheet) into the Capital sheet. "
     "From then on it no longer changes. Backup first.",
     ["year_state.py", "freeze", "--env", "{env}"], True, True, True),
    ("newyear", "Start & year end", "Prepare the next year end",
     "Each 31 December: copies the last year end's lines to the next year with the values blank - "
     "then type in the values from your statements. Backup first.",
     ["year_state.py", "new-year", "--env", "{env}"], True, False, True),
    ("setup", "Setup", "Create missing files",
     "Writes the templates, creates the dev examples and empty prod workbooks if they are missing. "
     "Never overwrites prod.",
     ["make_example_data.py"], False, False, True),
    ("devreset", "Setup", "Rebuild the dev example",
     "Recreates the dev example workbooks from scratch (dev only - prod is never touched).",
     ["make_example_data.py", "--dev-reset"], False, True, True),
    ("password", "Setup", "Set the prod password",
     "Asks for the password twice - run it in a PowerShell window in the project folder (Copy), not from here.",
     ["set_prod_password.py"], False, False, False),
]
CMD = {c[0]: c for c in COMMANDS}
GROUPS = ["Start & year end", "Workbook", "Setup"]
JLOCK = threading.Lock()
JOB = {"id": None, "title": "", "env": None, "state": "idle", "lines": [], "start": None, "end": None, "proc": None,
       "stop": False, "seq": 0}


def cmd_args(cid, env):
    return [a.replace("{env}", env) for a in CMD[cid][4]]


def shown(cid, env):
    return "python scripts\\" + " ".join(cmd_args(cid, env))


def load_last():
    try:
        return json.loads(LAST_RUNS.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_last(key, ok, secs):
    last = load_last()
    last[key] = {"at": dt.datetime.now().strftime("%Y-%m-%d %H:%M"), "ok": ok, "secs": round(secs)}
    try:
        LAST_RUNS.parent.mkdir(parents=True, exist_ok=True)
        LAST_RUNS.write_text(json.dumps(last, indent=1), encoding="utf-8")
    except OSError:
        pass


def jlog(line):
    with JLOCK:
        JOB["lines"].append(line.rstrip("\r\n"))
        del JOB["lines"][:-3000]
        JOB["seq"] += 1


def run_job(cid, env):
    t0 = time.time()
    jlog(f"=== {CMD[cid][2]}   {shown(cid, env)}")
    ok = False
    try:
        penv = dict(os.environ, PYTHONUNBUFFERED="1", PYTHONIOENCODING="utf-8")
        flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
        p = subprocess.Popen([sys.executable, "-u", str(SCRIPTS / CMD[cid][4][0])] + cmd_args(cid, env)[1:],
                             cwd=ROOT, env=penv, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                             stdin=subprocess.DEVNULL, text=True, encoding="utf-8", errors="replace",
                             bufsize=1, creationflags=flags)
        with JLOCK:
            JOB["proc"] = p
        for line in p.stdout:
            jlog(line)
        rc = p.wait()
        ok = rc == 0 and not JOB["stop"]
        jlog("Stopped." if JOB["stop"] else ("Done." if ok else f"Finished with an error (exit code {rc})."))
    except Exception as e:
        jlog(f"Could not run it: {e}")
    secs = time.time() - t0
    with JLOCK:
        JOB.update(state="done" if ok else ("stopped" if JOB["stop"] else "failed"), end=time.time(), proc=None)
        JOB["seq"] += 1
    save_last(f"{cid}:{env}" if CMD[cid][5] else cid, ok, secs)


def start_job(cid, env):
    c = CMD.get(cid)
    if c is None or not c[7]:
        return False, "this command cannot be run from here"
    with JLOCK:
        if JOB["state"] == "running":
            return False, "another command is still running"
        JOB.update(id=cid, title=c[2], env=env, state="running", lines=[], start=time.time(), end=None, stop=False,
                   seq=JOB["seq"] + 1)
    threading.Thread(target=run_job, args=(cid, env), daemon=True).start()
    return True, "started"


def stop_job():
    with JLOCK:
        JOB["stop"] = JOB["state"] == "running"
        p = JOB["proc"]
    if p is not None:
        try:
            p.terminate()
        except Exception:
            pass


def job_state(since=0):
    with JLOCK:
        return {k: JOB[k] for k in ("id", "title", "env", "state", "start", "end", "seq")} | {
            "lines": JOB["lines"][since:], "total": len(JOB["lines"]), "last": load_last()}


def commands(env):
    return {"groups": GROUPS, "items": [{"id": c[0], "group": c[1], "title": c[2], "help": c[3], "cmd": shown(c[0], env),
                                          "env": c[5], "confirm": c[6], "runnable": c[7]} for c in COMMANDS]}


def _date(x):
    try:
        d = dt.date.fromisoformat(str(x)[:10])
        return d if 2000 <= d.year <= 2100 else None
    except (TypeError, ValueError):
        return None


def plan_steps(sc, sc2=None, switch=None):
    """The plan's spending a year (today's CHF): a scenario's Gross Income needed less its other income,
    period by period. With sc2: sc up to and including the date `switch`, then sc2; the year of the
    switch is shared by the days spent in each (none when the switch is on 31 December)."""
    def steps(s):
        return [(b["year"], b["gross_chf"] - b.get("other_income_chf", 0)) for b in s.get("by_period", [])]

    def ended(s, yr):                         # expenses of s that have stopped (e.g. the boat), CHF a year in yr
        tot = 0.0
        for e in (s or {}).get("ending", []):
            d = _date(e["date"])
            if d:
                tot += e["chf"] * max(0.0, ((dt.date(yr + 1, 1, 1) - d).days - 1) / (dt.date(yr + 1, 1, 1) - dt.date(yr, 1, 1)).days
                                      if yr == d.year else (1.0 if yr > d.year else 0.0))
        return tot

    def end_years(s):
        ys = set()
        for e in (s or {}).get("ending", []):
            d = _date(e["date"])
            if d:
                ys |= {d.year, d.year + 1}
        return ys

    def at(st, y):
        v = st[0][1]
        for yy, vv in st:
            if yy <= y:
                v = vv
        return v

    a = steps(sc)
    if not a:
        return []
    b = steps(sc2) if sc2 and switch else []
    if not b:
        sc2 = None
    y = switch.year if sc2 else 9999
    share = ((switch - dt.date(y, 1, 1)).days + 1) / ((dt.date(y + 1, 1, 1) - dt.date(y, 1, 1)).days) if sc2 else 1.0

    def value(yr):
        va = at(a, yr) - ended(sc, yr)
        if yr < y:
            return va
        vb = at(b, yr) - ended(sc2, yr)
        if yr > y:
            return vb
        return va * share + vb * (1 - share)
    years = sorted({yy for yy, _ in a} | {yy for yy, _ in b} | ({y, y + 1} if sc2 else set()) | end_years(sc) | end_years(sc2))
    years = [yr for yr in years if yr >= a[0][0]]
    out = []
    for yr in years:
        v = value(yr)
        if not out or abs(out[-1][1] - v) > 0.5:
            out.append([yr, v])
    return out


def build(env, year=None, overrides=None, settings=None):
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
        out["pension"] = pm.load(pension_file(env), loaded, None, settings)
    except SheetError as e:
        out["errors"]["pension"] = str(e)
    except Exception as e:
        out["errors"]["pension"] = f"{pension_file(env).name}: {e}"
        traceback.print_exc()
    try:
        from pension import cost_of_living as col
        out["cost"] = col.load(cost_file(env), out["pension"], overrides)
    except SheetError as e:
        out["errors"]["cost of living"] = str(e)
    except Exception as e:
        out["errors"]["cost of living"] = f"{cost_file(env).name}: {e}"
        traceback.print_exc()
    # the scenario chosen on the forecast's pension page drives the plan's spending
    cost, ch = out.get("cost"), choice_of(env)
    names = [s["sheet"] for s in (cost or {}).get("scenarios", [])]
    chosen = ch["choice"] if ch["choice"] in names else None
    sw = _date(ch["switch"])
    then = ch["then"] if chosen and ch["then"] in names and ch["then"] != chosen and sw else None
    out["forecast"] = {"choice": chosen, "then": then, "switch": sw.isoformat() if then else None,
                       "switch_saved": ch["switch"], "then_saved": ch["then"], "options": names}
    if chosen and out["pension"]:
        sc = next(s for s in cost["scenarios"] if s["sheet"] == chosen)
        sc2 = next(s for s in cost["scenarios"] if s["sheet"] == then) if then else None
        steps = plan_steps(sc, sc2, sw)
        if steps:
            try:
                src = chosen + (" less its other income" if sc.get("other_income_chf") else "")
                if sc2:
                    src += f" until {sw:%d.%m.%Y}, then {then}" + (" less its other income" if sc2.get("other_income_chf") else "")
                out["pension"] = pm.load(pension_file(env), loaded, {"source": src, "steps": steps}, settings)
            except Exception as e:
                out["errors"]["pension"] = f"with scenario {chosen}: {e}"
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
        if u.path == "/api/commands":
            env = (q.get("env") or ["dev"])[0]
            return self._send(commands(env if env in ("dev", "prod") else "dev"))
        if u.path == "/api/job":
            since = (q.get("since") or ["0"])[0]
            return self._send(job_state(int(since) if since.isdigit() else 0))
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
        n = min(int(self.headers.get("Content-Length") or 0), 100_000)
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
        if self.path == "/api/run":
            cid, env = str(body.get("id", "")), str(body.get("env", "dev"))
            if env not in ("dev", "prod"):
                return self._send({"ok": False, "error": "unknown data area"}, code=400)
            if cid in CMD and CMD[cid][5] and env == "prod" and not auth.valid(self._token()):
                return self._send({"ok": False, "error": "Unlock prod first (Prod button, password)."}, code=401)
            ok, msg = start_job(cid, env)
            return self._send({"ok": ok, "error": None if ok else msg}, code=200 if ok else 409)
        if self.path == "/api/forecast":
            env, name = str(body.get("env", "dev")), body.get("scenario")
            if env not in ("dev", "prod"):
                return self._send({"ok": False, "error": "unknown data area"}, code=400)
            if env == "prod" and not auth.valid(self._token()):
                return self._send({"ok": False, "error": "Unlock prod first (Prod button, password)."}, code=401)
            if "then" in body:                    # the switch to a second scenario on a date
                then, sw = body.get("then"), _date(body.get("switch"))
                if then and not sw:
                    return self._send({"ok": False, "error": "Give the date of the switch."}, code=400)
                save_choice(env, then=str(then)[:80] if then else None, switch=sw.isoformat() if then else None)
                return self._send({"ok": True})
            save_choice(env, str(name)[:80] if name else None)
            return self._send({"ok": True})
        if self.path == "/api/cost/save":
            env = str(body.get("env", "dev"))
            if env not in ("dev", "prod"):
                return self._send({"ok": False, "error": "unknown data area"}, code=400)
            if env == "prod" and not auth.valid(self._token()):
                return self._send({"ok": False, "error": "Unlock prod first (Prod button, password)."}, code=401)
            from pension import cost_of_living as col
            try:
                n = col.save_amounts(cost_file(env), body.get("changes"))
            except PermissionError:
                return self._send({"ok": False, "error": f"{cost_file(env).name} is open in Excel: close it and press Save again."}, code=409)
            except (ValueError, KeyError) as e:
                return self._send({"ok": False, "error": str(e)}, code=400)
            return self._send({"ok": True, "saved": n})
        if self.path == "/api/pension/setting":     # Save of the + / - buttons on the forecast's pension page
            env = str(body.get("env", "dev"))
            if env not in ("dev", "prod"):
                return self._send({"ok": False, "error": "unknown data area"}, code=400)
            if env == "prod" and not auth.valid(self._token()):
                return self._send({"ok": False, "error": "Unlock prod first (Prod button, password)."}, code=401)
            from pension import model as pm
            try:
                v = pm.save_setting(pension_file(env), str(body.get("name", "")), body.get("value"))
            except PermissionError:
                return self._send({"ok": False, "error": f"{pension_file(env).name} is open in Excel: close it and press Save again."}, code=409)
            except (ValueError, TypeError) as e:
                return self._send({"ok": False, "error": str(e)}, code=400)
            return self._send({"ok": True, "value": v})
        if self.path == "/api/preview":         # the whole page data with unsaved expense amounts (nothing is written)
            env = str(body.get("env", "dev"))
            if env not in ("dev", "prod"):
                return self._send({"error": "unknown data area"}, code=400)
            if env == "prod" and not auth.valid(self._token()):
                return self._send({"error": "locked", "password_set": auth.password_set()}, code=401)
            ov = {}
            for ch in (body.get("changes") or [])[:500]:
                if isinstance(ch, dict) and isinstance(ch.get("row"), int) and isinstance(ch.get("amount"), (int, float)):
                    ov[(str(ch.get("sheet", "")), ch["row"])] = float(ch["amount"])
                elif isinstance(ch, dict) and isinstance(ch.get("row"), int) and "ends" in ch:
                    ov[("ends", str(ch.get("sheet", "")), ch["row"])] = str(ch["ends"] or "")[:10]
            st = {}
            for k, v in (body.get("settings") or {}).items() if isinstance(body.get("settings"), dict) else []:
                if k in ("Real_Return_pct",) and isinstance(v, (int, float)) and -5 <= v <= 15:
                    st[k] = float(v)
                elif k in ("Plan_End_Date", "Plan_Start_Date") and isinstance(v, str) and _date(v):
                    st[k] = _date(v).isoformat()
            year = body.get("year")
            try:
                return self._send(build(env, int(year) if str(year or "").isdigit() else None, ov, st))
            except Exception as e:
                traceback.print_exc()
                return self._send({"error": str(e)}, code=500)
        if self.path == "/api/stop":
            stop_job()
            return self._send({"ok": True})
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
