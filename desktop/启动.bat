@echo off
cd /d "%~dp0"
set "PY=C:\Users\missxin\.workbuddy\binaries\python\versions\3.13.12\python.exe"
if not exist "%PY%" goto FALLBACK
"%PY%" app.py
if errorlevel 1 goto APPERR
goto END
:FALLBACK
where python >nul 2>nul
if errorlevel 1 goto PYNOTFOUND
python app.py
if errorlevel 1 goto APPERR
goto END
:PYNOTFOUND
where py >nul 2>nul
if errorlevel 1 goto ERR
py -3 app.py
if errorlevel 1 goto APPERR
goto END
:APPERR
echo.
echo [ERROR] app.py failed. See traceback above.
echo.
pause
goto END
:ERR
echo.
echo [ERROR] Python not found.
echo.
pause
:END
