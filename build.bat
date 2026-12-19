@echo off
REM Builds QA Command Centre into release\QACommandCentre (copy that whole folder to Mom's laptop).
setlocal
cd /d "%~dp0"

set PY=python
where py >nul 2>nul && set PY=py -3

echo [1/4] Creating virtual environment...
if not exist .venv %PY% -m venv .venv || goto :error
call .venv\Scripts\activate.bat

echo [2/4] Installing packages...
python -m pip install --upgrade pip -q
python -m pip install -r requirements.txt pyinstaller -q || goto :error

echo [3/4] Checking the app...
set QACC_DATA_DIR=%TEMP%\qacc_build_check
python manage.py check || goto :error
python sample\make_weeks.py 8 || goto :error
python sample\make_reports.py || goto :error

echo [4/4] Building the app (takes a minute or two)...
set DJANGO_SETTINGS_MODULE=qacc.settings
pyinstaller --noconfirm --clean --onedir --console --name "QACommandCentre" --icon app.ico ^
  --add-data "config.json;." --add-data "report_types.json;." --add-data "app.ico;." ^
  --add-data "core\templates;core\templates" --add-data "core\static;core\static" ^
  --add-data "fieldops\templates;fieldops\templates" --collect-submodules fieldops ^
  --collect-submodules django.contrib.auth --collect-submodules django.contrib.sessions --collect-submodules django.contrib.contenttypes ^
  --collect-submodules core --collect-submodules qacc --collect-submodules callover ^
  --collect-data pptx --hidden-import waitress ^
  launcher.py || goto :error
set QACC_DATA_DIR=

REM Keep any saved data (database, reports, uploads) from a previous build
if exist "release\QACommandCentre\data" (
  if exist "release\_data_backup" rmdir /s /q "release\_data_backup"
  move "release\QACommandCentre\data" "release\_data_backup" >nul
)
if exist release\QACommandCentre rmdir /s /q release\QACommandCentre
if not exist release mkdir release
xcopy /e /i /q /y "dist\QACommandCentre" "release\QACommandCentre" >nul
if exist "release\_data_backup" move "release\_data_backup" "release\QACommandCentre\data" >nul
copy /y config.json "release\QACommandCentre\" >nul
if exist config.local.json copy /y config.local.json "release\QACommandCentre\" >nul
copy /y report_types.json "release\QACommandCentre\" >nul
copy /y "HOW TO USE.txt" "release\QACommandCentre\" >nul
copy /y "FIELD COLLECTIONS - SETUP FOR IT.txt" "release\QACommandCentre\" >nul
if exist LAYOUT.pptx copy /y LAYOUT.pptx "release\QACommandCentre\" >nul
xcopy /e /i /q /y "sample\weeks" "release\QACommandCentre\Sample files\Call-over weeks" >nul
xcopy /e /i /q /y "sample\reports" "release\QACommandCentre\Sample files\Other reports" >nul

echo.
echo Done! Copy the folder release\QACommandCentre to Mom's laptop,
echo then right-click QACommandCentre.exe ^> Send to ^> Desktop (create shortcut).
explorer release
exit /b 0

:error
echo.
echo Build failed - scroll up to see the error.
pause
exit /b 1
