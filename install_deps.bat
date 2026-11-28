@echo off
chcp 65001 >nul
echo 正在安装依赖库...
python -m pip install pdf2docx docx2pdf tkinterdnd2
if errorlevel 1 (
    echo.
    echo python 不在 PATH 中，尝试用 py 启动器安装...
    py -3 -m pip install pdf2docx docx2pdf tkinterdnd2
)
echo.
echo 安装完成！
pause
