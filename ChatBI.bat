@echo off
chcp 65001 >nul
cd /d "%~dp0daily_report_automation"
python chat.py
pause
