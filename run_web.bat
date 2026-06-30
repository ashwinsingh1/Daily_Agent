@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
echo.
echo  Starting Daily Agent Web UI...
echo  Open your browser at: http://localhost:8000
echo.
python "%~dp0server.py"
pause
