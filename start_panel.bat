@echo off
title Excel Bot Panel
cd /d "%~dp0"

if not exist "bot_panel.py" (
    echo bot_panel.py is not in this folder:
    echo %cd%
    echo Copy bot_panel.py and excel_human_bot.py here, then run this again.
    pause
    exit /b 1
)

if exist ".venv\Scripts\python.exe" (
    set "PY=.venv\Scripts\python.exe"
) else (
    set "PY=python"
)

"%PY%" -c "import playwright" 2>nul
if errorlevel 1 (
    echo Playwright is not installed for %PY%.
    echo Run this once, then start the panel again:
    echo     "%PY%" -m pip install playwright
    pause
    exit /b 1
)

echo Starting the panel. Leave this window open (you can minimise it).
echo Close it, or press Quit in the panel, to stop everything.
start "" cmd /c "timeout /t 2 /nobreak >nul & start http://127.0.0.1:8765"
"%PY%" bot_panel.py --no-browser
echo.
echo The panel has stopped. Any error is shown above.
pause