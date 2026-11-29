#!/usr/bin/env python3
"""
Set or change the password for the prod data in the dashboard.

    python scripts\\set_prod_password.py

The password is stored only as a salted hash in config/prod_auth.json. If you forget it,
run this script again to set a new one (your data files are not affected).
"""
import getpass
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import auth  # noqa: E402


def main():
    if auth.password_set():
        print("A prod password is already set; entering a new one replaces it.")
    while True:
        p1 = getpass.getpass("New prod password (at least 8 characters): ")
        if len(p1) < 8:
            print("Too short, try again.")
            continue
        if getpass.getpass("Repeat it: ") != p1:
            print("The two entries differ, try again.")
            continue
        break
    auth.set_password(p1)
    print(f"Saved (as a hash) in {auth.AUTH_FILE}. It takes effect immediately.")


if __name__ == "__main__":
    main()
