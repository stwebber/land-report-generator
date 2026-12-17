@echo off
title 地政報表快速產製系統
cd /d "%~dp0"
echo 正在啟動地政報表產製系統，請稍候...
"C:\Users\jim66\AppData\Local\Programs\Python\Python311\python.exe" app.py
if errorlevel 1 (
    echo.
    echo 程式異常結束，請按任意鍵關閉視窗...
    pause >nul
)
