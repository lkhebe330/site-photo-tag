@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (
  echo 這台電腦還沒裝 Python，請先執行 _程式\第一次安裝.bat
  pause
  exit /b
)
py "_程式\施工照片填表.py" %*
pause
