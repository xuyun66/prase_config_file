@echo off
chcp 936 >/dev/null 2>&1
echo ========================================
echo   配置文件解析工具 - 打包脚本
echo ========================================
echo.

cd /d "%~dp0"

set EXE_NAME=配置文件解析工具
echo [1/3] 正在打包...
"C:\Python36-32\python.exe" -m PyInstaller --onefile --name %EXE_NAME% --console prase_read_config_file.py
if %errorlevel% neq 0 (
    echo.
    echo [错误] 打包失败，请检查 Python 环境和依赖库。
    pause
    exit /b 1
)

echo.
echo [2/3] 复制 exe 到当前目录...
copy /y dist\%EXE_NAME%.exe . >nul

echo [3/3] 清理临时文件...
rmdir /s /q build 2>nul
rmdir /s /q dist 2>nul
del /q %EXE_NAME%.spec 2>nul

echo.
echo ========================================
echo   打包完成: %EXE_NAME%.exe
echo ========================================
pause
