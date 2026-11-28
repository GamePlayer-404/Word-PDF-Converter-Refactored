@echo off
chcp 65001 >nul
echo ========================================
echo        文件转换工具 - 启动中...
echo ========================================
echo.
cd /d "%~dp0"
pythonw "文件转换工具.py"
if errorlevel 1 (
    echo 启动失败，尝试用 python 启动...
    python "文件转换工具.py"
    pause
)
