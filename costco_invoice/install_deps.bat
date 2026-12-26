@echo off
chcp 65001 >nul
python --version
if errorlevel 1 exit /b 1
echo 此工具仅使用 Python 3.9+ 标准库，无需安装第三方依赖。
pause
