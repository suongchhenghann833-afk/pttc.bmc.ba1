@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>nul
if %errorlevel%==0 goto use_py

where python >nul 2>nul
if errorlevel 1 (
  echo Python was not found. Install Python 3 and try again.
  pause
  exit /b 1
)
if exist server.crt if exist server.key goto use_python_https
python -u server.py --open-browser
goto server_stopped

:use_python_https
python -u server.py --host 0.0.0.0 --certfile server.crt --keyfile server.key --open-browser
goto server_stopped

:use_py
if exist server.crt if exist server.key goto use_py_https
py -3 -u server.py --open-browser
goto server_stopped

:use_py_https
py -3 -u server.py --host 0.0.0.0 --certfile server.crt --keyfile server.key --open-browser

:server_stopped
echo.
echo The attendance server has stopped.
pause
