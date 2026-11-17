@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Create the Python environment using README.md first.
  pause
  exit /b 1
)
echo MultiPPT native window rehearsal. Settings come from show.yaml. Type help or quit.
".venv\Scripts\python.exe" -m multippt run examples\04-live-demo\show.yaml
set "multippt_result=%errorlevel%"
if not "%multippt_result%"=="0" pause
exit /b %multippt_result%
