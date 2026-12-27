@echo off
chcp 65001 >nul
cd /d "%~dp0"
python run_demo.py
if errorlevel 1 (
  echo.
  echo 统一装配失败，请查看上面的错误信息。
) else (
  echo.
  echo 已生成检查版和正式版，文件在 demo_data 文件夹。
)
pause
