@echo off
chcp 65001 >nul
cd /d "%~dp0"
python create_examples.py
if errorlevel 1 goto :error
python shoprecon.py --orders "examples\orders" --payments "examples\payments" --output "演示对账报告.xlsx"
if errorlevel 1 goto :error
pause
exit /b 0
:error
echo 运行失败。请确认已安装 Python 和 openpyxl，并查看上方错误信息。
pause
exit /b 1
