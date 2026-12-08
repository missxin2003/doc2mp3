@echo off
cd /d "%~dp0"
set "PY=C:\Users\missxin\.workbuddy\binaries\python\versions\3.13.12\python.exe"
if not exist "%PY%" goto FALLBACK
set PORT=3000
"%PY%" server.py
goto END
:FALLBACK
where python >nul 2>nul
if errorlevel 1 goto NOPY
set PORT=3000
python server.py
goto END
:NOPY
echo.
echo [ERROR] Python not found.
echo.
pause
:END
