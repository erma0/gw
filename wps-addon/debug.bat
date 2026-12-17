@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
title WPS 插件调试

rem wpsjs 内部靠 REG QUERY 查找 WPS 安装路径，PATH 里若混入 Python Impacket 的 reg.py
rem 会被抢先命中并报错，所以先把 System32 顶到最前。
set "PATH=C:\Windows\System32;%PATH%"

if not exist "node_modules\wpsjs" (
    echo [错误] 未安装依赖，请先在本目录执行 npm install
    echo.
    pause
    exit /b 1
)

echo 正在启动 WPS 调试，窗口保持打开；关闭窗口或按 Ctrl+C 结束。
echo 调试版使用独立标识 xkl-gw-wps-dev，可与正式版同时安装。
echo.
call node scripts\debug.js
if errorlevel 1 (
    echo.
    echo [失败] 调试启动异常退出，具体原因见上方日志。
    pause
)
endlocal
