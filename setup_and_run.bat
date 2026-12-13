@echo off
setlocal
cd /d "%~dp0"
title StudyAI - RAG Study Helper

rem ---------------------------------------------------------------
rem  One-click setup and start for StudyAI (RAG Study Helper).
rem  First run: installs Python 3.12 if needed, the packages, and
rem  asks for a Groq API key. Later runs: starts the app straight away.
rem ---------------------------------------------------------------

if not exist "app.py" (
    echo.
    echo Please extract the zip file first:
    echo right-click the zip, choose "Extract All", then open the extracted
    echo folder and double-click setup_and_run.bat there.
    echo.
    pause
    exit /b 1
)

set "VPY=venv_local\Scripts\python.exe"
if exist "%VPY%" goto packages

echo ================================================================
echo  First-time setup. This needs internet and takes 5 to 15 minutes.
echo ================================================================
echo.

call :find_python
if defined PY goto make_venv

echo Installing Python 3.12 for your user account. No admin rights needed...
where winget >nul 2>&1
if not errorlevel 1 winget install -e --id Python.Python.3.12 --scope user --accept-package-agreements --accept-source-agreements
call :find_python
if defined PY goto make_venv

echo Downloading Python 3.12 from python.org...
powershell -NoProfile -ExecutionPolicy Bypass -Command "[Net.ServicePointManager]::SecurityProtocol = 'Tls12'; Invoke-WebRequest -UseBasicParsing 'https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe' -OutFile (Join-Path $env:TEMP 'python-3.12.10-amd64.exe')"
if exist "%TEMP%\python-3.12.10-amd64.exe" "%TEMP%\python-3.12.10-amd64.exe" /quiet InstallAllUsers=0 Include_launcher=0 Include_test=0 PrependPath=0
call :find_python
if defined PY goto make_venv

echo.
echo Python 3.12 could not be installed automatically.
echo Install it from https://www.python.org/downloads/release/python-31210/
echo then double-click setup_and_run.bat again.
goto failed

:make_venv
echo Using Python: %PY%
echo Creating the app's own Python environment...
"%PY%" -m venv venv_local || goto failed

:packages
rem Install packages on the first run, and again whenever requirements.txt changes.
fc /b requirements.txt venv_local\requirements.installed >nul 2>&1
if not errorlevel 1 goto apikey
echo.
echo Installing or updating packages. This can take a few minutes...
"%VPY%" -m pip install --upgrade pip
"%VPY%" -m pip install -r requirements.txt || goto failed
copy /y requirements.txt venv_local\requirements.installed >nul

:apikey
if exist ".env" goto run
echo.
echo ================================================================
echo  The AI features need a free Groq API key.
echo  Get one at https://console.groq.com/keys
echo  Sign in, click "Create API Key", then copy the key.
echo ================================================================
set "GROQ_KEY="
set /p "GROQ_KEY=Paste your Groq API key here and press Enter: "
if not defined GROQ_KEY goto nokey
> ".env" echo GROQ_API_KEY=%GROQ_KEY%
echo Key saved in the .env file.
goto run

:nokey
echo.
echo No key entered. The app will open, but AI answers will not work until
echo you run this file again and paste a key.

:run
echo.
echo Starting StudyAI... your browser will open in a moment.
echo Keep this window open while you use the app. Close it to stop the app.
echo.
start "" /b powershell -NoProfile -WindowStyle Hidden -Command "for ($i = 0; $i -lt 180; $i++) { try { Invoke-WebRequest -UseBasicParsing -TimeoutSec 2 'http://localhost:8501/_stcore/health' | Out-Null; Start-Process 'http://localhost:8501'; break } catch { Start-Sleep -Seconds 1 } }"
"%VPY%" -m streamlit run app.py --server.headless true --server.port 8501 --browser.gatherUsageStats false
echo.
echo The app has stopped. If you see an error above, copy it and send it to the team.
pause
exit /b 0

:failed
echo.
echo Setup did not finish. Check your internet connection and run this file again.
echo If it still fails, copy the error above and send it to the team.
pause
exit /b 1

:find_python
set "PY="
if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" set "PY=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if defined PY exit /b 0
if exist "%ProgramFiles%\Python312\python.exe" set "PY=%ProgramFiles%\Python312\python.exe"
if defined PY exit /b 0
for /f "delims=" %%P in ('py -3.12 -c "import sys; print(sys.executable)" 2^>nul') do set "PY=%%P"
exit /b 0
