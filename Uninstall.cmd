@echo off
title PPT SVG Editable
if not exist "%~dp0uninstall.ps1" goto unzip
if not exist "%~dp0tools\wait-powerpoint.ps1" goto unzip
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0uninstall.ps1" -Ask
set result=%errorlevel%
echo.
pause
exit /b %result%

:unzip
chcp 65001 >nul
echo Unzip the whole folder first, then open Uninstall.cmd in the unzipped folder.
echo 请先解压整个文件夹，再打开解压后文件夹里的 Uninstall.cmd。
echo.
pause
exit /b 1
