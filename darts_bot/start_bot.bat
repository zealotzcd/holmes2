@echo off
chcp 65001 >nul
cd /d "%~dp0"
python play_darts_holmes.py
pause
