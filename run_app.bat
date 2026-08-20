@echo off
setlocal
set "PYTHON_CMD="
if exist "C:\Users\User\AppData\Local\Python\bin\python.exe" set "PYTHON_CMD=C:\Users\User\AppData\Local\Python\bin\python.exe"
where python >nul 2>nul
if %errorlevel%==0 if not defined PYTHON_CMD set "PYTHON_CMD=python"
if not defined PYTHON_CMD (
    where py >nul 2>nul
    if %errorlevel%==0 set "PYTHON_CMD=py"
)
if not defined PYTHON_CMD (
    echo Python was not found. Install Python 3.11+ and try again.
    pause
    exit /b 1
)
%PYTHON_CMD% -m pip install -r requirements.txt
%PYTHON_CMD% -m streamlit run app.py --server.address 127.0.0.1 --server.port 8502
