@echo off
rem Refreshes the .\wheels folder so the installer can run fully offline.
rem Run on any internet-connected PC that has Python + pip (MicroStation's Python is used if present).
setlocal
cd /d "%~dp0"
set "PY=C:\ProgramData\Bentley\PowerPlatformPython\python\python.exe"
if not exist "%PY%" set "PY=python"

set "OPTS=--only-binary=:all: --platform win_amd64 --python-version 3.12 --implementation cp -c constraints.txt -d wheels --disable-pip-version-check"
"%PY%" -m pip download %OPTS% -r requirements.txt || goto :fail
"%PY%" -m pip download %OPTS% -r requirements-optional.txt || echo WARNING: optional wheels not downloaded.
echo.
echo Wheels saved to %~dp0wheels
pause
exit /b 0
:fail
echo ERROR: could not download required wheels.
pause
exit /b 1
