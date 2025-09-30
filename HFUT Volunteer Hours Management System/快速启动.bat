@echo off
chcp 65001 >nul
title 志愿者时长管理系统 - 快速启动
cls

echo ========================================
echo   计算机与信息系青年志愿者协会
echo     时长信息管理系统 v2.0
echo ========================================
echo.

echo 选择启动方式：
echo.
echo [1] 运行EXE版本 (推荐)
echo [2] 运行Python源代码版本
echo [3] 安装/检查依赖
echo [4] 查看项目说明
echo [0] 退出
echo.

set /p choice="请输入选择 (0-4): "

if "%choice%"=="1" goto run_exe
if "%choice%"=="2" goto run_python
if "%choice%"=="3" goto install_deps
if "%choice%"=="4" goto show_readme
if "%choice%"=="0" goto exit
goto invalid_choice

:run_exe
echo.
echo 启动EXE版本...
if exist "志愿者时长管理系统_完整版_v2.exe" (
    start "" "志愿者时长管理系统_完整版_v2.exe"
) else if exist "志愿者时长管理系统_完整版.exe" (
    start "" "志愿者时长管理系统_完整版.exe"
) else if exist "志愿者时长管理系统.exe" (
    start "" "志愿者时长管理系统.exe"
) else (
    echo [错误] 未找到EXE文件！
    echo 请先构建EXE文件或选择Python版本。
    pause
)
goto exit

:run_python
echo.
echo 启动Python版本...
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未找到Python环境！
    pause
    goto exit
)

if exist "volunteer_full_no_pandas.py" (
    python volunteer_full_no_pandas.py
) else if exist "Volunteer.py" (
    python Volunteer.py
) else (
    echo [错误] 未找到Python源代码文件！
    pause
)
goto exit

:install_deps
echo.
echo 运行依赖安装脚本...
if exist "安装依赖.bat" (
    call "安装依赖.bat"
) else (
    echo [错误] 未找到依赖安装脚本！
    pause
)
goto exit

:show_readme
echo.
echo 打开项目说明...
if exist "项目说明.md" (
    start "" "项目说明.md"
) else if exist "使用说明.txt" (
    start "" "使用说明.txt"
) else (
    echo [错误] 未找到说明文档！
    pause
)
goto exit

:invalid_choice
echo.
echo [错误] 无效选择，请重新选择。
pause
cls
goto start

:exit
exit
