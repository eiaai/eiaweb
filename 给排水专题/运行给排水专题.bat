@echo off
chcp 65001 >nul
cd /d "%~dp0"
python "生成给排水专题.py"
if errorlevel 1 (
  echo.
  echo 生成失败，请查看上面的错误信息。
) else (
  echo.
  echo 生成完成，成果在“生成成果”文件夹。
)
pause