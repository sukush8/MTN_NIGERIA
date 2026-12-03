@echo off
REM ============================================================
REM  MTN Dashboard CRBT+Lyrics and Callerfeel - send by e-mail
REM ============================================================
REM  Double-click to e-mail "MTN Dashboard CRBT+Lyrics and Callerfeel.html"
REM  (attached) to the recipients listed in Send_Dashboard_Mail.ps1 ($recipients),
REM  sent from your own Outlook account, through the Outlook desktop app, with the Key Insight / Highlights /
REM  Lowlights screenshots from the Mail_Screenshots folder in the mail body.
REM
REM  To review the mail in Outlook before sending, run:
REM      Send_Dashboard_Mail.bat preview
REM ============================================================
setlocal
set "DATA_DIR=%~dp0"
if "%DATA_DIR:~-1%"=="\" set "DATA_DIR=%DATA_DIR:~0,-1%"
cd /d "%DATA_DIR%"

echo.
echo ============================================================
echo  MTN Dashboard CRBT+Lyrics and Callerfeel - send by e-mail
echo ============================================================
echo.

set "PS_ARGS="
if /i "%~1"=="preview" set "PS_ARGS=-Preview"

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%DATA_DIR%\Send_Dashboard_Mail.ps1" %PS_ARGS%

if not %ERRORLEVEL%==0 (
    echo.
    echo [ERROR] Mail was not sent - see the message above.
    pause
    endlocal & exit /b 1
)

echo.
pause
endlocal & exit /b 0
