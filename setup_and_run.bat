@echo off
setlocal
cd /d "%~dp0"
title RAG Study Helper
set "PY=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
set "VPY=venv_local\Scripts\python.exe"

if exist "%VPY%" goto packages

echo Setting up RAG Study Helper for the first time...
if not exist "%PY%" (
    echo Installing Python 3.12...
    winget install -e --id Python.Python.3.12 --scope user --accept-package-agreements --accept-source-agreements
)
if not exist "%PY%" (
    echo Python 3.12 could not be installed automatically.
    goto failed
)
"%PY%" -m venv venv_local || goto failed

:packages
rem Install packages on the first run, and again whenever requirements.txt changes.
fc /b requirements.txt venv_local\requirements.installed >nul 2>&1
if not errorlevel 1 goto run
echo Installing or updating packages. This can take a few minutes...
"%VPY%" -m pip install --upgrade pip
"%VPY%" -m pip install -r requirements.txt || goto failed
copy /y requirements.txt venv_local\requirements.installed >nul

:run
echo.
echo Starting RAG Study Helper...
echo Keep this window open while you use the app. Close it to stop the app.
echo.
start "" cmd /c "timeout /t 20 /nobreak >nul & start http://localhost:8501"
"%VPY%" -m streamlit run app.py --server.headless true --browser.gatherUsageStats false
echo.
echo The app has stopped. If you see an error above, copy it and send it to Claude.
pause
exit /b

:failed
echo.
echo Setup did not finish. Copy the error above and send it to Claude.
pause
