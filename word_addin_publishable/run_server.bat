@echo off
set "PYTHON_EXE=D:\hangul2ms\.venv\Scripts\python.exe"
set "SERVER_PY=D:\hangul2ms\word_addin_publishable\server.py"

echo =======================================================================
echo     Starting Secure Office Web Add-in Server (https://localhost:3000)
echo =======================================================================
"%PYTHON_EXE%" "%SERVER_PY%" 3000
pause
