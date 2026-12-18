@echo off
rem Land Report Generator - start
rem NOTE: keep this file pure ASCII. UTF-8 Chinese + chcp 65001 makes
rem cmd.exe misread batch lines (echo truncated) on some PCs.
setlocal
rem pushd supports UNC paths (\\server\share\...) by mapping a
rem temporary drive letter; cd /d does not.
pushd "%~dp0"
title Land Report Generator

rem --- Detect Python 3 (py launcher first, then python, then python3) ---
rem Each candidate must really run and report version 3, so the
rem Microsoft Store stub "python" shortcut is rejected.
set "PY="
py -3 -c "import sys;exit(0 if sys.version_info[0]==3 else 1)" >nul 2>&1
if not errorlevel 1 set "PY=py -3"
if defined PY goto :py_found
python -c "import sys;exit(0 if sys.version_info[0]==3 else 1)" >nul 2>&1
if not errorlevel 1 set "PY=python"
if defined PY goto :py_found
python3 -c "import sys;exit(0 if sys.version_info[0]==3 else 1)" >nul 2>&1
if not errorlevel 1 set "PY=python3"
if defined PY goto :py_found
echo [ERROR] Python 3 was not found on this computer.
echo Please install Python from https://www.python.org/downloads/
echo During installation, tick "Add python.exe to PATH", then run this file again.
pause
popd
exit /b 1
:py_found

%PY% -c "import docx, customtkinter, PIL, qrcode, flask, rapidocr_onnxruntime" >nul 2>&1
if not errorlevel 1 goto :run_app
echo First run: installing required packages...
%PY% -m pip install -r requirements.txt
%PY% -c "import docx, customtkinter, PIL, qrcode, flask, rapidocr_onnxruntime" >nul 2>&1
if not errorlevel 1 goto :run_app
echo.
echo [ERROR] Package installation failed. The program cannot start.
echo Check the network connection and run this file again,
echo or run manually:  %PY% -m pip install -r requirements.txt
pause
popd
exit /b 1

:run_app
%PY% app.py
if not errorlevel 1 goto :done
echo.
echo [ERROR] The program ended with an error. Please screenshot the messages above.
pause
:done
popd
endlocal
