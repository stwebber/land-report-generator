@echo off
chcp 65001 >nul
title 地政公文報表產製系統 - 更新程式
cd /d "%~dp0"
echo ============================================
echo   地政公文報表產製系統 - 一鍵更新
echo ============================================
echo.
where git >nul 2>nul
if errorlevel 1 (
    echo [錯誤] 這台電腦找不到 git，無法自動更新。
    echo 請改到 GitHub 下載最新版 ZIP，解壓縮後覆蓋這個資料夾：
    echo https://github.com/stwebber/land-report-generator
    echo.
    pause
    exit /b 1
)
if not exist ".git" (
    echo [錯誤] 這個資料夾不是用 git 下載的，無法自動更新。
    echo 請改到 GitHub 下載最新版 ZIP，解壓縮後覆蓋這個資料夾：
    echo https://github.com/stwebber/land-report-generator
    echo.
    pause
    exit /b 1
)
echo 正在從 GitHub 拉取最新版本，請稍候...
echo.
git pull
if errorlevel 1 (
    echo.
    echo [錯誤] 更新失敗，可能是網路問題，或本機檔案有改動造成衝突。
    echo 請確認網路後再試一次；還是不行的話，
    echo 請改到 GitHub 下載最新版 ZIP，解壓縮後覆蓋這個資料夾：
    echo https://github.com/stwebber/land-report-generator
    echo.
    pause
    exit /b 1
)
echo.
echo ============================================
echo   更新完成！現在可以開啟程式使用了。
echo ============================================
echo.
pause
