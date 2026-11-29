@echo off
rem Starts the pension and expenses dashboard (http://localhost:8060). Close this window to stop it.
cd /d "%~dp0"
python scripts\finance_dashboard.py
pause
