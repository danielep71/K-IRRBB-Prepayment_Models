@echo off
setlocal EnableExtensions
set "REPO_ROOT=%~dp0.."
cd /d "%REPO_ROOT%"

set "SCRIPT=%~dp0Certify-Workbook.ps1"

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   "%SCRIPT%"
    echo.
    pause
    exit /b 1
)

rem Runs every stage of docs\EXCEL_EVIDENCE.md on the checked-out commit, the
rem test and the production build, and writes evidence.md and session.log in
rem a new build\evidence-SHORTSHA-TIME folder of the checkout. Excel stays
rem visible; click Enable Content if Excel asks for it.

rem The full path of the first Python 3.10+ found, so every later step uses
rem the interpreter that passed the check, whatever "py" defaults to.
set "PY="
for /f "usebackq tokens=1* delims==" %%a in (`python -c "import sys; print('PY=' + sys.executable if sys.version_info >= (3, 10) else '')" 2^>nul`) do if "%%a"=="PY" set "PY=%%b"
if not defined PY (
    for /f "usebackq tokens=1* delims==" %%a in (`py -3 -c "import sys; print('PY=' + sys.executable if sys.version_info >= (3, 10) else '')" 2^>nul`) do if "%%a"=="PY" set "PY=%%b"
)
if not defined PY (
    echo ERROR: Python 3.10 or later was not found on PATH.
    echo.
    pause
    exit /b 1
)

rem The build requirements are hash-locked; installing them changes nothing
rem in the checkout.
set "INSTALL="
set "MISSING="
"%PY%" -c "import xlsxwriter" >nul 2>nul || set "MISSING=1"
if defined MISSING (
    echo The build requirements are not installed for:
    echo   "%PY%"
    set /p "INSTALL=Install them now from tools\requirements-build.txt? [Y/n]: "
)
if defined MISSING if /i not "%INSTALL%"=="n" (
    "%PY%" -m pip install --require-hashes --only-binary=:all: -r tools\requirements-build.txt
)
"%PY%" -c "import xlsxwriter" >nul 2>nul
if errorlevel 1 (
    echo ERROR: the build requirements are not installed. Run, from the checkout:
    echo   "%PY%" -m pip install --require-hashes --only-binary=:all: -r tools\requirements-build.txt
    echo.
    pause
    exit /b 1
)

echo Prepayment Excel evidence run
echo.
echo Repository:
echo   "%CD%"
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" -Python "%PY%"
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
    echo SUCCESS: every stage passed. Send build\evidence-...\evidence.md.
) else if "%RC%"=="2" (
    echo BEST EFFORT: every stage passed, but not on 64-bit Excel. Send evidence.md.
) else (
    echo FAILED: see evidence.md and session.log in the build\evidence-... folder.
)
echo.
pause
exit /b %RC%
