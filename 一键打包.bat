@echo off
chcp 65001 >nul
title Excel合并工具 - 一键打包
echo ==========================================
echo     Excel合并工具 - 一键打包脚本
echo ==========================================
echo.

:: 设置路径变量（根据你的实际路径修改）
set "PROJECT_DIR=C:\Users\Administrator\Desktop\项目文件\exceladd"
set "ICON_WEBP=OIP-C.webp"
set "ICON_ICO=OIP-C.ico"
set "SCRIPT_NAME=excel_merge_tool_v23.py"
set "APP_NAME=Excel合并工具"

:: 切换到项目目录
cd /d "%PROJECT_DIR%"
echo 当前工作目录: %PROJECT_DIR%
echo.

:: ========== 第1步：检查环境 ==========
echo [1/6] 检查 Python 环境...
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未找到 Python！
    echo 请从 https://www.python.org/downloads/ 下载安装
    echo 安装时勾选 "Add Python to PATH"
    pause
    exit /b 1
)
echo [OK] Python 已安装

:: ========== 第2步：安装依赖 ==========
echo.
echo [2/6] 安装必要库...
echo   - 安装 Pillow（图标转换）...
pip install pillow -q
if errorlevel 1 (
    echo [错误] Pillow 安装失败
    pause
    exit /b 1
)

echo   - 安装 PyInstaller（打包工具）...
pip install pyinstaller -q
if errorlevel 1 (
    echo [错误] PyInstaller 安装失败
    pause
    exit /b 1
)
echo [OK] 依赖库安装完成

:: ========== 第3步：转换图标 ==========
echo.
echo [3/6] 转换图标格式...
if exist "%ICON_ICO%" del "%ICON_ICO%" >nul 2>&1

:: 创建临时 Python 脚本转换图标
echo from PIL import Image; img = Image.open('%ICON_WEBP%'); img.save('%ICON_ICO%', format='ICO', sizes=[(256,256), (128,128), (64,64), (32,32), (16,16)]); print('[OK] 图标转换成功') > _temp_icon.py

python _temp_icon.py
if errorlevel 1 (
    echo [错误] 图标转换失败，请检查 %ICON_WEBP% 是否存在
    del _temp_icon.py >nul 2>&1
    pause
    exit /b 1
)
del _temp_icon.py >nul 2>&1
echo [OK] 图标已转换为 %ICON_ICO%

:: ========== 第4步：清理旧文件 ==========
echo.
echo [4/6] 清理旧的构建文件...
if exist "build" (
    echo   删除 build 文件夹...
    rmdir /s /q "build"
)
if exist "dist" (
    echo   删除 dist 文件夹...
    rmdir /s /q "dist"
)
if exist "*.spec" (
    echo   删除 .spec 文件...
    del "*.spec" >nul 2>&1
)
echo [OK] 清理完成

:: ========== 第5步：执行打包 ==========
echo.
echo [5/6] 开始打包程序...
echo.
echo 打包参数：
echo   模式: 单文件 (--onefile)
echo   类型: 窗口程序 (--windowed)
echo   名称: %APP_NAME%
echo   图标: %ICON_ICO%
echo   资源: %ICON_WEBP%
echo.
echo [提示] 正在打包，请耐心等待（可能需要几分钟）...
echo.

pyinstaller --onefile --windowed --name "%APP_NAME%" --icon "%ICON_ICO%" --add-data "%ICON_WEBP%;." --clean --noconfirm "%SCRIPT_NAME%"

if errorlevel 1 (
    echo.
    echo [错误] 打包失败！
    echo 请检查上方错误信息
    pause
    exit /b 1
)

:: ========== 第6步：完成 ==========
echo.
echo [6/6] 打包完成！
echo.
echo ==========================================
echo [成功] 打包完成！
echo ==========================================
echo.
echo 输出文件位置:
echo    %PROJECT_DIR%\dist\%APP_NAME%.exe
echo.

:: 显示文件信息
if exist "dist\%APP_NAME%.exe" (
    for %%F in ("dist\%APP_NAME%.exe") do (
        echo 文件大小: %%~zF 字节
        echo 生成时间: %%~tF
    )
)

echo.
echo 使用说明:
echo    1. 打开 dist 文件夹
echo    2. 双击 "%APP_NAME%.exe" 即可运行
echo    3. 可以将 exe 复制到桌面或其他位置使用
echo.

:: 询问是否打开目录
choice /c YN /n /m "是否打开输出目录？(Y/N): "
if errorlevel 1 if not errorlevel 2 (
    explorer "%PROJECT_DIR%\dist"
)

echo.
echo 按任意键退出...
pause >nul
