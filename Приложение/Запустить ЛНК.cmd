@echo off
chcp 65001 >nul
title ЛНК
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File "%~dp0lnk-pomoshnik.ps1"
if %errorlevel%==0 exit /b 0
echo.
echo ЛНК не открылась, код %errorlevel%. Сделайте снимок этого окна и пришлите его.
echo Работать можно и без помощника: откройте файл ЛНК.html двойным щелчком.
echo.
pause
