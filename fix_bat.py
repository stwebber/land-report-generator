# -*- coding: utf-8 -*-
import os

target_dir = r"C:\Users\jim66\.gemini\antigravity\scratch\land_report_generator"

# 1. 啟動報表程式.bat (Windows 原生 CRLF + CP950 編碼，徹底解決 'd' 不是內部命令 與 亂碼問題)
bat_path = os.path.join(target_dir, "啟動報表程式.bat")
bat_lines = [
    "@echo off",
    "title 地政報表快速產製系統",
    'cd /d "%~dp0"',
    'echo 正在啟動地政報表產製系統，請稍候...',
    '"C:\\Users\\jim66\\AppData\\Local\\Programs\\Python\\Python311\\python.exe" app.py',
    "if errorlevel 1 (",
    "    echo.",
    "    echo 程式異常結束，請按任意鍵關閉視窗...",
    "    pause >nul",
    ")"
]
bat_content = "\r\n".join(bat_lines) + "\r\n"
with open(bat_path, "wb") as f:
    f.write(bat_content.encode("cp950"))

# 2. 一鍵啟動(無黑視窗).vbs (純 VBScript，雙擊直接無痕開啟視窗，不跳出黑底命令提示字元)
vbs_path = os.path.join(target_dir, "一鍵啟動(無黑視窗).vbs")
vbs_lines = [
    'Set ws = CreateObject("WScript.Shell")',
    'currentDir = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)',
    'ws.CurrentDirectory = currentDir',
    'pythonwPath = "C:\\Users\\jim66\\AppData\\Local\\Programs\\Python\\Python311\\pythonw.exe"',
    'ws.Run """" & pythonwPath & """ app.py", 0, False'
]
vbs_content = "\r\n".join(vbs_lines) + "\r\n"
with open(vbs_path, "wb") as f:
    f.write(vbs_content.encode("cp950"))

print("All launchers generated successfully with CRLF + CP950!")
