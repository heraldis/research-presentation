@echo off
setlocal
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (
  python show\refresh.py
) else (
  py -3 show\refresh.py
)
if errorlevel 1 echo Build failed. See the message above. Python 3.9+ is required.
pause