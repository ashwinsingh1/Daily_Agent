@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
echo Starting Daily Agent...
python "%~dp0daily_agent\agent.py"
pause
