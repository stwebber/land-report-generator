@echo off
rem Land Report Generator - update from GitHub (source version)
rem NOTE: keep this file pure ASCII (see start.bat for the reason).
setlocal
pushd "%~dp0"
git --version >nul 2>&1
if not errorlevel 1 goto :do_pull
echo [ERROR] Git was not found on this computer.
echo Install Git from https://git-scm.com/downloads then run this file again,
echo or download the latest zip and overwrite the program files
echo (app_config.json and settings.json are kept, your settings carry over):
echo https://github.com/stwebber/land-report-generator
pause
popd
exit /b 1
:do_pull
if exist ".git" goto :pull
echo [ERROR] This folder was not downloaded with git, cannot auto-update.
echo Download the latest zip and overwrite the program files:
echo https://github.com/stwebber/land-report-generator
pause
popd
exit /b 1
:pull
git pull
if not errorlevel 1 goto :done
echo.
echo [ERROR] Update failed. Check the network, or local changes may conflict.
echo You can also download the latest zip and overwrite the program files:
echo https://github.com/stwebber/land-report-generator
pause
:done
popd
endlocal
