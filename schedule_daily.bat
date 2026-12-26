@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo 请先运行 install.bat
  pause
  exit /b 1
)
set "TASKNAME=LimitUpHunter_0926"
set "SCRIPT=%~dp0main.py"
set "PYTHON=%~dp0.venv\Scripts\python.exe"
schtasks /Create /F /SC WEEKLY /D MON,TUE,WED,THU,FRI /TN "%TASKNAME%" /TR "\"%PYTHON%\" \"%SCRIPT%\"" /ST 09:26
if errorlevel 1 (
  echo 创建计划任务失败，请尝试以管理员身份运行本文件。
) else (
  echo 已创建工作日 09:26 自动筛选任务。
  echo 请确保电脑开机、未睡眠且网络正常。
)
pause
