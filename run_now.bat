@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist "%~dp0LimitUpHunter.exe" (
  echo 未找到 LimitUpHunter.exe。
  echo 请先从 GitHub Actions 的 Artifacts 下载并解压完整运行包。
  pause
  exit /b 1
)
start "LimitUpHunter" "%~dp0LimitUpHunter.exe"
