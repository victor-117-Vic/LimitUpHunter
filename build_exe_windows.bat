@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (
  echo 此脚本用于在 Windows 构建机上打包。你自己的电脑无需安装 Python。
  pause
  exit /b 1
)
py -3.12 -m venv .buildenv
call .buildenv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt pyinstaller
pyinstaller --noconfirm --clean --onefile --name LimitUpHunter ^
  --collect-all akshare --collect-all pandas --collect-all numpy ^
  --collect-all openpyxl main.py
echo.
echo EXE 输出位置：dist\LimitUpHunter.exe
pause
