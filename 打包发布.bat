@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ========================================
echo   打包免安装版（首次运行需联网装依赖）
echo ========================================
echo.
echo [1/3] 安装打包所需的依赖库...
python -m pip install --disable-pip-version-check pyinstaller pdf2docx docx2pdf pywin32 tkinterdnd2
if errorlevel 1 (
    py -3 -m pip install --disable-pip-version-check pyinstaller pdf2docx docx2pdf pywin32 tkinterdnd2
)
echo.
echo [2/3] 正在打包（需要几分钟，请耐心等待）...
python -m PyInstaller --noconfirm --clean --onedir --windowed ^
    --name "文件转换工具" ^
    --icon "icon.ico" ^
    --collect-all tkinterdnd2 ^
    "文件转换工具.py"
if errorlevel 1 (
    echo.
    echo 打包失败！请检查上方错误信息。
    pause
    exit /b 1
)
echo.
echo [3/3] 生成发布压缩包...
copy /y "使用说明.txt" "dist\文件转换工具\" >nul
powershell -NoProfile -Command "Compress-Archive -Path 'dist\文件转换工具' -DestinationPath 'Word-PDF-Converter-发布版.zip' -Force"
echo.
echo 完成！
echo   发布文件：Word-PDF-Converter-发布版.zip
echo   发给对方 - 解压后双击 文件转换工具.exe 即可直接使用，
echo   无需安装 Python 或任何依赖库。
echo   （Word → PDF 仍需对方电脑装有 Microsoft Office Word）
pause
