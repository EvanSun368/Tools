@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo 正在安装 DMR 误码率监测工具所需依赖...
where py >nul 2>nul
if %errorlevel%==0 (
    py -m pip install -r requirements.txt
) else (
    python -m pip install -r requirements.txt
)

if %errorlevel%==0 (
    echo.
    echo 依赖安装完成。
) else (
    echo.
    echo 依赖安装失败，请检查 Python / pip 环境或网络。
)
pause
