@echo off
setlocal
cd /d "%~dp0"
set "RATE_FORMAT_PYTHON=%~dp0.venv\Scripts\python.exe"
if not exist "%RATE_FORMAT_PYTHON%" set "RATE_FORMAT_PYTHON=%USERPROFILE%\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
if not exist "%RATE_FORMAT_PYTHON%" set "RATE_FORMAT_PYTHON=python"
if "%~1"=="" (
  "%RATE_FORMAT_PYTHON%" -X utf8 -m scripts.format_research_report --wizard
) else (
  "%RATE_FORMAT_PYTHON%" -X utf8 -m market_rates.report_format %*
)
set "RATE_FORMAT_EXIT=%ERRORLEVEL%"
if not "%RATE_FORMAT_EXIT%"=="0" pause
exit /b %RATE_FORMAT_EXIT%
