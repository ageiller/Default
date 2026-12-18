@echo off
REM ======================================================================
REM  Time-series update - launcher
REM  Double-click this file, then choose 1 or 2.
REM ======================================================================

REM ---------- your settings (edit once) ----------------------------------
REM Folder holding ts_framework.py, ts_watcher.py, ts_outlook.py, config.xlsx
set "WORKDIR=C:\Data\ts"
set "IMPORT=C:\Data\import"
set "ARCHIVE=C:\Data\archive"
REM Shared mailbox address, or leave empty for your own inbox
set "MAILBOX="
REM Outlook sub-folder if a rule moves the emails, e.g. Inbox/BofA (empty = Inbox)
set "FOLDER="
REM Hours of emails checked by default
set "HOURS=24"
REM -----------------------------------------------------------------------

cd /d "%WORKDIR%" || (echo Folder not found: %WORKDIR% & pause & exit /b 1)

REM Use the project's virtual environment (.venv) if there is one, else the Python on the PATH
set "PY=python"
if exist "%WORKDIR%\.venv\Scripts\python.exe" set "PY=%WORKDIR%\.venv\Scripts\python.exe"
"%PY%" -c "import pandas, openpyxl, pyarrow" 2>nul || (echo Python or packages missing - see requirements.txt & pause & exit /b 1)

set "MAILOPT="
if not "%MAILBOX%"=="" set "MAILOPT=--mailbox %MAILBOX%"
if not "%FOLDER%"=="" set "MAILOPT=%MAILOPT% --folder "%FOLDER%""

:menu
cls
echo.
echo   Time-series update
echo   ==================
echo.
echo   1  Run constantly
echo        check the last %HOURS%h of emails, then keep watching the inbox
echo        and the import folder until this window is closed (or Ctrl+C)
echo.
echo   2  Catch up only
echo        check the past emails, save any missing file, load it, then stop
echo.
echo   3  Quit
echo.
choice /c 123 /n /m "  Your choice (1, 2 or 3): "
if errorlevel 3 exit /b 0
if errorlevel 2 goto catchup
if errorlevel 1 goto constant

:constant
title Time-series update - running
echo.
"%PY%" ts_watcher.py --outlook %MAILOPT% --lookback %HOURS% --import-dir "%IMPORT%" --archive-dir "%ARCHIVE%"
echo.
echo   Watcher stopped.
pause
goto menu

:catchup
echo.
set "H=%HOURS%"
set /p "H=  How many hours back? (Enter = %HOURS%): "
title Time-series update - catch up
echo.
"%PY%" ts_watcher.py --outlook --once %MAILOPT% --lookback %H% --import-dir "%IMPORT%" --archive-dir "%ARCHIVE%"
echo.
if errorlevel 1 (echo   Finished with errors - see above.) else (echo   Catch-up finished.)
echo   Latest report: %WORKDIR%\reports\latest_report.pdf
echo.
pause
goto menu
