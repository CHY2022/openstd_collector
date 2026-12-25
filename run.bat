@echo off
chcp 936 >nul
title 国家标准清单采集 - openstd
cd /d "%~dp0"

echo ============================================================
echo   全国标准信息公共服务平台 国家标准清单采集
echo ============================================================
echo.

set "PYEXE=python"
where python >nul 2>nul
if errorlevel 1 set "PYEXE=py"
%PYEXE% --version >nul 2>nul
if errorlevel 1 (
    echo [错误] 未检测到 Python。
    echo 请先安装 Python 3.8 以上版本, 安装时务必勾选 "Add Python to PATH"。
    echo 下载地址: https://www.python.org/downloads/
    echo.
    pause
    exit /b 1
)

echo [1/3] 检查并安装依赖 (首次运行需要联网)...
%PYEXE% -m pip install -r requirements.txt -i https://pypi.tuna.tsinghua.edu.cn/simple
if errorlevel 1 echo [提示] 依赖安装返回非零, 若程序仍能运行可忽略。
echo.

echo ============================================================
echo   请选择要采集的国家标准类别:
echo     1 = 强制性国家标准
echo     2 = 推荐性国家标准
echo     3 = 指导性技术文件
echo ============================================================
set "CATEGORY="
set /p "CATEGORY=请输入类别编号 (1/2/3, 直接回车默认 2): "

if "%CATEGORY%"=="" set "CATEGORY=2"
if "%CATEGORY%"=="1" goto RUN
if "%CATEGORY%"=="2" goto RUN
if "%CATEGORY%"=="3" goto RUN

echo [错误] 无效的类别编号: %CATEGORY%
echo 请输入 1、2 或 3。
echo.
pause
exit /b 1

:RUN
echo.
echo [2/3] 开始采集: 类别 %CATEGORY%
echo       采集中可随时关闭窗口; 下次双击会自动接着上次进度继续。
echo.

%PYEXE% openstd_collector.py --category %CATEGORY%

echo.
echo [3/3] 完成。结果文件: 标准清单.xlsx (与本文件同一目录)
echo.
pause