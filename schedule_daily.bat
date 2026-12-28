@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist "%~dp0LimitUpHunter.exe" (
  echo 未找到 LimitUpHunter.exe，请先下载并解压完整运行包。
  pause
  exit /b 1
)
set "TASKNAME=LimitUpHunter_Daily"
set "EXE=%~dp0LimitUpHunter.exe"
schtasks /Create /F /SC WEEKLY /D MON,TUE,WED,THU,FRI /ST 09:26 /TN "%TASKNAME%" /TR "\"%EXE%\" --wait"
echo 已创建周一至周五 09:26 计划任务；电脑需开机且网络可用。
pause
