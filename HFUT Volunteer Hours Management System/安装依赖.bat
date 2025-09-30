@echo off
chcp 65001 >nul
title 安装项目依赖
echo ========================================
echo   志愿者时长管理系统
echo   依赖安装脚本
echo ========================================
echo.

echo 正在检查Python环境...
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未找到Python环境！
    echo 请先安装Python，然后重新运行此脚本。
    pause
    exit /b 1
)

echo Python环境检查通过。
echo.

echo 正在安装依赖库...
echo.

echo 安装 openpyxl (Excel文件支持)...
pip install openpyxl
if errorlevel 1 (
    echo [警告] openpyxl 安装失败，Excel功能可能不可用
) else (
    echo [成功] openpyxl 安装完成
)

echo.
echo 检查 tkinter (GUI界面支持)...
python -c "import tkinter; print('tkinter 可用')" 2>nul
if errorlevel 1 (
    echo [警告] tkinter 不可用，请确保Python完整安装
) else (
    echo [成功] tkinter 可用
)

echo.
echo ========================================
echo 依赖安装完成！
echo.
echo 现在您可以：
echo 1. 双击运行 "志愿者时长管理系统_完整版.exe"
echo 2. 或运行 "python volunteer_full_no_pandas.py"
echo ========================================
echo.
pause
