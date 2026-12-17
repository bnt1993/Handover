@echo off
setlocal
cd /d "%~dp0"
where py >nul 2>nul
if not errorlevel 1 (
 py -3 Handover.py
) else (
 python Handover.py
)
if errorlevel 1 (
 echo Check Python 3.9 or newer and handover.db in the same folder.
 pause
)
