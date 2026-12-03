
@echo off
REM ============================================================
REM  MTN Nigeria - Automation Dashboards - Refresh & Open
REM ============================================================
REM  This batch file:
REM    1) Re-reads all the CSV files in this folder (including any
REM       incremental data you have added since the last run)
REM    2) Recomputes every dashboard (Monthly Summary, Yearly,
REM       RBT_Base, IVR, IN, Payment Method, Price Point)
REM    3) Writes MTN_NG_Dashboard.html in this same folder
REM    4) Opens it in your default browser
REM
REM  Place this file, engine.py, dashboard_template.html and
REM  xlsx.full.min.js in:
REM  <this project folder>
REM
REM  Then just double-click this file whenever you add new data.
REM ============================================================
 
setlocal
set "DATA_DIR=%~dp0"
if "%DATA_DIR:~-1%"=="\" set "DATA_DIR=%DATA_DIR:~0,-1%"
cd /d "%DATA_DIR%"
 
echo.
echo ============================================================
echo  MTN Nigeria Dashboards - refreshing from CSV files in:
echo  %DATA_DIR%
echo ============================================================
echo.
 
REM ---- Locate a Python interpreter ----
where python >nul 2>nul
if %ERRORLEVEL%==0 (
    set "PYEXE=python"
) else (
    where py >nul 2>nul
    if %ERRORLEVEL%==0 (
        set "PYEXE=py"
    ) else (
        echo [ERROR] Python was not found on this PC.
        echo Please install Python 3.10+ from https://www.python.org/downloads/
        echo and make sure "Add python.exe to PATH" is checked during install.
        pause
        exit /b 1
    )
)
 
REM ---- Make sure pandas is available (only installs the first time) ----
%PYEXE% -c "import pandas" >nul 2>nul
if not %ERRORLEVEL%==0 (
    echo Installing required Python package "pandas" - first run only, please wait...
    %PYEXE% -m pip install --quiet pandas
)
 
REM ---- Run the dashboard engine ----
%PYEXE% "%DATA_DIR%\engine.py" "%DATA_DIR%" "%DATA_DIR%"
 
if not %ERRORLEVEL%==0 (
    echo.
    echo [ERROR] Dashboard generation failed - see the message above.
    pause
    exit /b 1
)
 
echo.
echo ============================================================
echo  Done. Opening MTN_NG_Dashboard.html ...
echo ============================================================
start "" "%DATA_DIR%\MTN_NG_Dashboard.html"
 
endlocal
 









