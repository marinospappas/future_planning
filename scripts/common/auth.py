"""
The prod password. Only a salted hash is stored (config/prod_auth.json), never the password.
Set or change it with:   python scripts\\set_prod_password.py

The password protects the dashboard's prod view. It does not encrypt the spreadsheet files
themselves: protect data/prod with your Windows account (and, if you like, BitLocker).
"""
import hashlib
import hmac
import json
import os
import secrets
import time

from .paths import CONFIG

AUTH_FILE = CONFIG / "prod_auth.json"
ITERATIONS = 300_000
SESSION_HOURS = 8
_sessions = {}            # token -> expiry time; forgotten when the server stops
_failures = []            # times of failed logins, to slow down guessing


def _hash(password, salt, iterations=ITERATIONS):
    return hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), bytes.fromhex(salt), iterations).hex()


def password_set():
    return AUTH_FILE.exists()


def set_password(password):
    CONFIG.mkdir(parents=True, exist_ok=True)
    salt = secrets.token_hex(16)
    AUTH_FILE.write_text(json.dumps({"salt": salt, "iterations": ITERATIONS,
                                     "hash": _hash(password, salt)}, indent=1), encoding="utf-8")
    try:
        os.chmod(AUTH_FILE, 0o600)
    except OSError:
        pass


def check_password(password):
    """Returns a session token if the password is right, else None. Waits after repeated failures."""
    if not password_set():
        return None
    now = time.time()
    _failures[:] = [t for t in _failures if now - t < 600]
    if len(_failures) >= 5:
        time.sleep(3)
    cfg = json.loads(AUTH_FILE.read_text(encoding="utf-8"))
    ok = hmac.compare_digest(_hash(password, cfg["salt"], int(cfg.get("iterations", ITERATIONS))), cfg["hash"])
    if not ok:
        _failures.append(now)
        return None
    token = secrets.token_urlsafe(32)
    _sessions[token] = now + SESSION_HOURS * 3600
    return token


def valid(token):
    exp = _sessions.get(token or "")
    if exp and exp > time.time():
        return True
    _sessions.pop(token or "", None)
    return False


def logout(token):
    _sessions.pop(token or "", None)
