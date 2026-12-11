@echo off
setlocal EnableExtensions
set "REPO_ROOT=%~dp0.."
cd /d "%REPO_ROOT%"

set "SCRIPT=%~dp0Export-Workbook.ps1"

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   "%SCRIPT%"
    echo.
    pause
    exit /b 1
)

rem Stage 6 of docs\EXCEL_EVIDENCE.md. Exports the VBA of a saved workbook
rem and compares it with the commit it was built from. Drag the closed .xlsm
rem onto this file, or give its path as the first argument; when the file is
rem double-clicked, it is asked for. The build and the commit are read from
rem the workbook's .build.json record; without one, the build is asked for
rem and the checked-out commit is used. The export and the staged manifest
rem go to a new folder under the ignored build\ folder of the checkout.
set "WORKBOOK=%~1"
set "DEFAULT_WORKBOOK=%CD%\build\prepay-test.xlsm"
if not defined WORKBOOK (
    set /p "WORKBOOK=Workbook to compare [%DEFAULT_WORKBOOK%]: "
)
if not defined WORKBOOK set "WORKBOOK=%DEFAULT_WORKBOOK%"
set "WORKBOOK=%WORKBOOK:"=%"

if not exist "%WORKBOOK%" (
    echo ERROR: Workbook not found:
    echo   "%WORKBOOK%"
    echo.
    pause
    exit /b 1
)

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

set "BUILD="
set "COMMIT="
set "RECORD=%WORKBOOK%.build.json"
if exist "%RECORD%" (
    for /f "usebackq tokens=1,2" %%a in (`call "%PY%" -c "import json, os; r = json.load(open(os.environ['RECORD'], encoding='utf-8-sig')); print(r['build'], r['commit'])"`) do (
        set "BUILD=%%a"
        set "COMMIT=%%b"
    )
)
if not defined COMMIT (
    set "RECORD="
    set "COMMIT=HEAD"
    set /p "BUILD=No build record. Build, Test or Production [Test]: "
)
if not defined BUILD set "BUILD=test"
set "STAGE_BUILD="
if /i "%BUILD%"=="test" set "STAGE_BUILD=test"
if /i "%BUILD%"=="t" set "STAGE_BUILD=test"
if /i "%BUILD%"=="production" set "STAGE_BUILD=production"
if /i "%BUILD%"=="p" set "STAGE_BUILD=production"
if not defined STAGE_BUILD (
    echo ERROR: the build must be Test or Production: "%BUILD%"
    echo.
    pause
    exit /b 1
)

for /f %%s in ('powershell.exe -NoProfile -Command "Get-Date -Format yyyyMMdd-HHmmss"') do set "STAMP=%%s"
set "OUT=%CD%\build\compare-%STAGE_BUILD%-%STAMP%"

echo Prepayment workbook source round trip
echo.
echo Workbook, closed in every Excel window:
echo   "%WORKBOOK%"
echo Build and commit:
echo   "%STAGE_BUILD%" build of "%COMMIT%"
if not defined RECORD echo   (no .build.json record: the checked-out commit is used)
echo Export and manifest:
echo   "%OUT%"
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" -WorkbookPath "%WORKBOOK%" -OutputFolder "%OUT%\export"
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" goto done

"%PY%" tools\components.py stage --build %STAGE_BUILD% --commit %COMMIT% --out "%OUT%\stage"
set "RC=%ERRORLEVEL%"
if not "%RC%"=="0" goto done

"%PY%" tools\components.py compare --manifest "%OUT%\stage\manifest.json" --export "%OUT%\export"
set "RC=%ERRORLEVEL%"

:done
echo.
if "%RC%"=="0" (
    echo SUCCESS: the workbook holds exactly the components of the commit.
) else (
    echo FAILED: the round trip returned exit code %RC%. See the messages above.
)
echo.
pause
exit /b %RC%
