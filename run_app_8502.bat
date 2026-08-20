@echo off
setlocal
cd /d "%~dp0"
set "PYTHON_CMD=C:\Users\User\AppData\Local\Python\bin\python.exe"
if not exist "%PYTHON_CMD%" (
    echo Python was not found at %PYTHON_CMD%.
    pause
    exit /b 1
)
"%PYTHON_CMD%" -m streamlit run app.py --server.address 127.0.0.1 --server.port 8502 --server.headless true
