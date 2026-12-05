@echo off
setlocal EnableExtensions
set "REPO_ROOT=%~dp0.."
cd /d "%REPO_ROOT%"

set "SCRIPT=%~dp0Build-Workbook.ps1"

if not exist "%SCRIPT%" (
    echo ERROR: PowerShell script not found:
    echo   "%SCRIPT%"
    echo.
    pause
    exit /b 1
)

rem Stage 1 of docs\EXCEL_EVIDENCE.md for the checked-out commit. Builds the
rem test or production workbook into the ignored build\ folder of the
rem checkout, replaced on every run. The build is the first argument, Test or
rem Production; when the file is double-clicked, it is asked for.
set "BUILD=%~1"
if not defined BUILD (
    set /p "BUILD=Build, Test or Production [Test]: "
)
if not defined BUILD set "BUILD=Test"
set "NAME="
if /i "%BUILD%"=="test" set "NAME=prepay-test.xlsm"
if /i "%BUILD%"=="t" set "NAME=prepay-test.xlsm"
if /i "%BUILD%"=="production" set "NAME=prepay.xlsm"
if /i "%BUILD%"=="p" set "NAME=prepay.xlsm"
if not defined NAME (
    echo ERROR: the build must be Test or Production: "%BUILD%"
    echo.
    pause
    exit /b 1
)
if /i "%NAME%"=="prepay.xlsm" (set "BUILD=Production") else (set "BUILD=Test")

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
"%PY%" -c "import xlsxwriter" >nul 2>nul
if errorlevel 1 (
    echo ERROR: the build requirements are not installed. Run, from the checkout:
    echo   "%PY%" -m pip install --require-hashes --only-binary=:all: -r tools\requirements-build.txt
    echo.
    pause
    exit /b 1
)

set "OUTPUT=%CD%\build\%NAME%"
if not exist "%CD%\build\" mkdir "%CD%\build"

echo Prepayment workbook build
echo.
echo Repository:
echo   "%CD%"
echo Build:
echo   "%BUILD%"
echo Workbook, replaced if it exists:
echo   "%OUTPUT%"
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" -Build %BUILD% -OutputPath "%OUTPUT%" -Python "%PY%" -Force
set "RC=%ERRORLEVEL%"

echo.
if "%RC%"=="0" (
    echo SUCCESS: the workbook was built from the checked-out commit.
    echo Open it, run Debug - Compile VBAProject, then the stages of
    echo docs\EXCEL_EVIDENCE.md. Close it without saving.
) else (
    echo FAILED: the build returned exit code %RC%. See the messages above.
)
if "%RC%"=="0" echo   "%OUTPUT%"
echo.
pause
exit /b %RC%
