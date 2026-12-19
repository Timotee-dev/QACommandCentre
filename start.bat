@echo off
REM Runs QA Command Centre from source (for testing on your own laptop, no .exe needed).
cd /d "%~dp0"
if not exist .venv (
  echo First run: setting up...
  python -m venv .venv || goto :error
  call .venv\Scripts\activate.bat
  python -m pip install -q -r requirements.txt || goto :error
) else (
  call .venv\Scripts\activate.bat
)
python launcher.py
exit /b 0
:error
echo Setup failed - is Python installed and on PATH?
pause
