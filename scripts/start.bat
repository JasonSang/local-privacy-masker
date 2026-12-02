@echo off
chcp 65001 >nul
rem Local privacy masker launcher (Windows)
cd /d "%~dp0"
python run.py
if errorlevel 1 (
  echo.
  echo 启动失败，请确认已安装 Python 3.9+ 并已加入 PATH。
  pause
)
