@echo off
chcp 65001 >nul
title 简历工作台 - 本地可视化编辑器
cd /d "%~dp0"
echo 正在启动简历编辑器...
start "" cmd /c "timeout /t 2 /nobreak >nul && start "" http://127.0.0.1:8899/"
"D:\Nodejs\node.exe" server.mjs
echo.
echo 服务器已停止。按任意键关闭窗口。
pause >nul
