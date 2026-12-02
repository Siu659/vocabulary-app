@echo off
rem Double-click launcher for the vocabulary converter.
rem Finds the .py next to this file and runs it with the py launcher,
rem falling back to "python" if py is unavailable.
cd /d "%~dp0"
set "SCRIPT="
for %%f in ("*.py") do if not defined SCRIPT set "SCRIPT=%%~ff"
if not defined SCRIPT (
  echo [!] No .py file found in this folder.
  pause
  exit /b 1
)
where py >nul 2>nul
if not errorlevel 1 (
  py "%SCRIPT%"
) else (
  python "%SCRIPT%"
)
if errorlevel 1 pause
