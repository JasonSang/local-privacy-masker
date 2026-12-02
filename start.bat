@echo off
chcp 65001 >nul
rem Local privacy masker - one-click launcher (Windows)
cd /d "%~dp0scripts"
python run.py
if errorlevel 1 (
  echo.
  echo Failed to start. Please make sure Python 3.9+ is installed and in PATH.
  pause
)
