@echo off
set PYTHONIOENCODING=utf-8
chcp 65001 > nul
cd /d "%~dp0.."
python local_tools\notion_sync.py --login
pause
