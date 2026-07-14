@echo off
chcp 65001 >nul
title Excel合并工具 - 打包脚本
echo ==========================================
echo     Excel合并工具 - 自动化打包脚本
echo ==========================================
echo.

:: 设置路径变量
set "PROJECT_DIR=C:\Users\Administrator\Desktop\项目文件\exceladd"
set "ICON_WEBP=OIP-C.webp"
set "ICON_ICO=OIP-C.ico"
set "SCRIPT_NAME=excel_merge_tool_v23.py"
set "APP_NAME=Excel合并工具"
set "PYTHON_SCRIPT=convert_icon.py"

cd /d "%PROJECT_DIR%"

echo [1/5] 检查必要文件...
if not exist "%SCRIPT_NAME%" (
    echo ❌ 错误：找不到主程序文件 %SCRIPT_NAME%
    pause
    exit /b 1
)

if not exist "%ICON_WEBP%" (
    echo ❌ 错误：找不到图标文件 %ICON_WEBP%
    echo 请确保图标文件位于: %PROJECT_DIR%\%ICON_WEBP%
    pause
    exit /b 1
)

echo ✅ 文件检查通过
echo.

:: 检查 Python 和必要库
echo [2/5] 检查 Python 环境...
python --version >nul 2>&1
if errorlevel 1 (
    echo ❌ 错误：未找到 Python，请确保 Python 已安装并添加到环境变量
    pause
    exit /b 1
)

echo ✅ Python 已安装

:: 检查/安装必要库
echo.
echo 检查必要库...
python -c "import PIL" >nul 2>&1
if errorlevel 1 (
    echo 📦 安装 Pillow（用于图标转换）...
    pip install pillow -q
    if errorlevel 1 (
        echo ❌ Pillow 安装失败
        pause
        exit /b 1
    )
)

python -c "import PyInstaller" >nul 2>&1
if errorlevel 1 (
    echo 📦 安装 PyInstaller（用于打包）...
    pip install pyinstaller -q
    if errorlevel 1 (
        echo ❌ PyInstaller 安装失败
        pause
        exit /b 1
    )
)
echo ✅ 依赖库检查完成
echo.

:: 转换图标格式
echo [3/5] 转换图标格式（webp → ico）...
if exist "%ICON_ICO%" (
    echo 🗑️  删除旧的 ico 文件...
    del "%ICON_ICO%" >nul 2>&1
)

:: 创建临时 Python 脚本进行转换
echo from PIL import Image; import sys; img = Image.open(r'%PROJECT_DIR%\%ICON_WEBP%'); img.save(r'%PROJECT_DIR%\%ICON_ICO%', format='ICO', sizes=[(256,256), (128,128), (64,64), (32,32), (16,16)]); print('图标转换成功') > "%PYTHON_SCRIPT%"

python "%PYTHON_SCRIPT%"
if errorlevel 1 (
    echo ❌ 图标转换失败
    del "%PYTHON_SCRIPT%" >nul 2>&1
    pause
    exit /b 1
)

:: 删除临时脚本
del "%PYTHON_SCRIPT%" >nul 2>&1

if not exist "%ICON_ICO%" (
    echo ❌ 图标文件未生成
    pause
    exit /b 1
)
echo ✅ 图标转换完成: %ICON_ICO%
echo.

:: 清理旧的构建文件
echo [4/5] 清理旧的构建文件...
if exist "build" (
    echo 🗑️  删除 build 文件夹...
    rmdir /s /q "build"
)
if exist "dist" (
    echo 🗑️  删除 dist 文件夹...
    rmdir /s /q "dist"
)
if exist "*.spec" (
    echo 🗑️  删除旧的 .spec 文件...
    del "*.spec" >nul 2>&1
)
echo ✅ 清理完成
echo.

:: 执行打包
echo [5/5] 开始打包程序（这可能需要几分钟）...
echo.
echo 打包参数：
echo   - 单文件模式 (--onefile)
echo   - 窗口模式 (--windowed)
echo   - 程序名称: %APP_NAME%
echo   - 程序图标: %ICON_ICO%
echo   - 包含资源: %ICON_WEBP%
echo.

pyinstaller --onefile --windowed --name "%APP_NAME%" --icon "%ICON_ICO%" --add-data "%ICON_WEBP%;." --clean --noconfirm "%SCRIPT_NAME%"

if errorlevel 1 (
    echo.
    echo ❌ 打包失败！请检查错误信息
    pause
    exit /b 1
)

echo.
echo ==========================================
echo ✅ 打包成功！
echo ==========================================
echo.
echo 📂 输出位置:
echo    %PROJECT_DIR%\dist\%APP_NAME%.exe
echo.
echo 📊 文件信息:
if exist "dist\%APP_NAME%.exe" (
    for %%F in ("dist\%APP_NAME%.exe") do (
        echo    大小: %%~zF 字节 (%%~zF / 1024 / 1024 MB)
        echo    修改时间: %%~tF
    )
)
echo.
echo 🚀 使用说明:
echo    1. 双击 dist 文件夹中的 "%APP_NAME%.exe" 即可运行
echo    2. 可以将 exe 文件复制到任意位置使用
echo    3. 如需重新打包，再次运行此脚本即可
echo.
echo ==========================================

:: 询问是否打开输出目录
set /p open_dir="是否打开输出目录？(Y/N): "
if /i "%open_dir%"=="Y" (
    explorer "%PROJECT_DIR%\dist"
)

pause
