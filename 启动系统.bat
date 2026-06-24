@echo off
chcp 65001 >nul
title 订单统计管理系统

:: 如果 node_modules 不存在，自动安装依赖（首次运行时启用，若已打包则跳过）
if not exist "node_modules\" (
    echo 首次运行，正在安装依赖...
    node.exe npm install
    if %ERRORLEVEL% neq 0 (
        echo 依赖安装失败！请检查网络或重新解压。
        pause
        exit /b
    )
)

:: 启动服务器
echo 系统启动中，即将打开浏览器...
start http://localhost:3000
node.exe server.js
pause