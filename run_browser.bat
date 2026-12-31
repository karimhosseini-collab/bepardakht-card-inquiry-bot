@echo off
chcp 65001 >nul
cd /d "%~dp0"
python -m pip install -r requirements.txt
if errorlevel 1 (
  echo نصب پیش‌نیازها ناموفق بود.
  pause
  exit /b 1
)
python -m playwright install chromium
if errorlevel 1 (
  echo نصب مرورگر Chromium ناموفق بود.
  pause
  exit /b 1
)
python browser_session.py
pause
