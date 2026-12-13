"""
Where everything lives. The project folder looks like this:

    Pension_Planning_and_Tracking/
        scripts/            the Python code (this folder) - no data in here
            common/         shared helpers (paths, spreadsheet reading, password)
            pension/        pension and investment model
            expenses/       expense tracker model
            web/            the dashboard page
        auth/               prod_auth.json (the prod password, stored as a hash)
        config/             settings.json (where the exchange-rates file is)
        templates/          empty spreadsheets to copy when you start a new area or year
        data/
            dev/            example numbers, for building and testing
                pension/    pension_plan.xlsx
                expenses/   expenses_<year>.xlsx (one file per year)
            prod/           your real numbers (password protected in the dashboard)
                pension/
                expenses/
        docs/               README and notes

Set the environment variable PPT_ROOT to use the project from another place.
"""
import os
from pathlib import Path

ROOT = Path(os.environ.get("PPT_ROOT") or Path(__file__).resolve().parents[2])
SCRIPTS = ROOT / "scripts"
WEB = SCRIPTS / "web"
CONFIG = ROOT / "config"
AUTH = ROOT / "auth"
TEMPLATES = ROOT / "templates"
DATA = ROOT / "data"
ENVS = ("dev", "prod")
PENSION_FILE = "pension_plan.xlsx"
COST_FILE = "Cost of Living.xlsx"


def data_dir(env, area):
    """data/<env>/<area>, e.g. data/dev/pension. env is 'dev' or 'prod', area 'pension' or 'expenses'."""
    if env not in ENVS:
        raise ValueError(f"unknown data area {env!r}")
    if area not in ("pension", "expenses"):
        raise ValueError(f"unknown area {area!r}")
    return DATA / env / area


def pension_file(env):
    return data_dir(env, "pension") / PENSION_FILE


def cost_file(env):
    return data_dir(env, "pension") / COST_FILE


def expense_files(env):
    """{year: path} for every expenses_<year>.xlsx in the area."""
    out = {}
    for p in sorted(data_dir(env, "expenses").glob("expenses_*.xlsx")):
        tail = p.stem.split("_")[-1]
        if tail.isdigit() and not p.name.startswith("~$"):
            out[int(tail)] = p
    return out
