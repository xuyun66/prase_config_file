@echo off
chcp 936 >nul 2>&1
setlocal enabledelayedexpansion
echo ========================================
echo   配置文件解析工具 - 打包脚本
echo ========================================
echo.

cd /d "%~dp0"

rem 生成时间戳（Windows 文件名不允许冒号，统一用 . 分隔）
set STAMP=
for /f "usebackq delims=" %%I in (`powershell -NoProfile -Command "Get-Date -Format 'yyyy.MM.dd_HH.mm.ss'"`) do set STAMP=%%I
if "!STAMP!"=="" (
    for /f "tokens=2 delims==" %%I in ('wmic os get LocalDateTime /value 2^>nul') do set DT=%%I
    if not "!DT!"=="" set STAMP=!DT:~0,4!.!DT:~4,2!.!DT:~6,2!_!DT:~8,2!.!DT:~10,2!.!DT:~12,2!
)
if "!STAMP!"=="" set STAMP=untimed

set EXE_NAME=配置文件解析工具_!STAMP!
set PYTHON_EXE=

rem ---- 1) 自动探测可用 Python ----
echo [1/4] 探测可用 Python...

rem 候选路径（按优先级排列），可按需追加
set CAND_1=C:\Python36-32\python.exe
set CAND_2=D:\Python\Python37\python.exe
set CAND_3=C:\Python37\python.exe
set CAND_4=C:\Python38\python.exe
set CAND_5=C:\Python39\python.exe
set CAND_6=C:\Python310\python.exe

for /L %%i in (1,1,6) do (
    if "!PYTHON_EXE!"=="" (
        if exist "!CAND_%%i!" (
            set PYTHON_EXE=!CAND_%%i!
        )
    )
)

rem 若候选都不存在，尝试 PATH 上的 python
if "!PYTHON_EXE!"=="" (
    for /f "delims=" %%p in ('where python 2^>nul') do (
        if "!PYTHON_EXE!"=="" set PYTHON_EXE=%%p
    )
)

if "!PYTHON_EXE!"=="" (
    echo [错误] 未在已知路径与 PATH 中找到 python.exe。
    echo        请安装 Python 或将其加入 PATH 后重试。
    pause
    exit /b 1
)

echo       使用 Python: !PYTHON_EXE!
"!PYTHON_EXE!" --version

rem ---- 2) 检查并按需安装 PyInstaller ----
echo.
echo [2/4] 检查 PyInstaller...
"!PYTHON_EXE!" -c "import PyInstaller" 1>nul 2>nul
if errorlevel 1 (
    echo       未检测到 PyInstaller，正在安装...
    "!PYTHON_EXE!" -m pip install pyinstaller
    if errorlevel 1 (
        echo [错误] PyInstaller 安装失败。
        pause
        exit /b 1
    )
) else (
    echo       已安装。
)

rem ---- 3) 打包 ----
echo.
echo [3/4] 正在打包 !EXE_NAME!.exe ...
"!PYTHON_EXE!" -m PyInstaller --onefile --name "!EXE_NAME!" --console prase_read_config_file.py
if errorlevel 1 (
    echo.
    echo [错误] 打包失败，请检查上方 PyInstaller 输出。
    pause
    exit /b 1
)

rem ---- 4) 收尾：拷贝 exe，清理中间产物 ----
echo.
echo [4/4] 拷贝 exe 到当前目录并清理中间文件...
copy /y "dist\!EXE_NAME!.exe" . >nul
rmdir /s /q build 2>nul
rmdir /s /q dist 2>nul
del /q "!EXE_NAME!.spec" 2>nul

echo.
echo ========================================
echo   打包完成: !EXE_NAME!.exe
echo ========================================
pause
endlocal
