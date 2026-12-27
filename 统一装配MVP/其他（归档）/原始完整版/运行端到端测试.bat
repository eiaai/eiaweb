@echo off
chcp 65001 >nul
cd /d "%~dp0"
python test_e2e.py
if errorlevel 1 (
  echo.
  echo 测试失败，请查看上面的错误信息。
) else (
  echo.
  echo 测试通过，报告在 test_output\test_report.json。
)
pause
