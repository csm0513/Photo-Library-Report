@echo off
REM Photo Library Report - Windows launcher. Double-click to run.
setlocal
cd /d "%~dp0"

where py >nul 2>nul && (set PY=py -3) || (set PY=python)
%PY% --version >nul 2>nul || (
  echo Python 3 is not installed. Get it from https://www.python.org/downloads/ ^(tick "Add python.exe to PATH"^).
  pause & exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  echo First run: setting up... this takes a minute.
  %PY% -m venv .venv || (pause & exit /b 1)
  ".venv\Scripts\python.exe" -m pip install --upgrade pip -q
  ".venv\Scripts\python.exe" -m pip install -r requirements.txt -q || (pause & exit /b 1)
)

set /p FOLDER=Folder of photos to scan (you can drag it here):
set FOLDER=%FOLDER:"=%
echo.
echo How should photo contents be described?
echo   1 = Claude AI (cloud, best detail, needs ANTHROPIC_API_KEY)
echo   2 = Ollama (local and private, needs Ollama installed)
echo   3 = No AI, camera data only
set /p CHOICE=Choose 1, 2 or 3 [1]:
set ANALYZER=claude
if "%CHOICE%"=="2" set ANALYZER=ollama
if "%CHOICE%"=="3" set ANALYZER=none

if "%ANALYZER%"=="claude" if "%ANTHROPIC_API_KEY%"=="" set /p ANTHROPIC_API_KEY=Paste your Anthropic API key:

".venv\Scripts\python.exe" photo_report.py "%FOLDER%" --analyzer %ANALYZER%
echo.
pause
