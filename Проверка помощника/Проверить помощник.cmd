@echo off
chcp 65001 >nul
title Проверка помощника ЛНК
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File "%~dp0lnk-proverka.ps1"
if %errorlevel%==0 goto end
echo.
echo Проверка не прошла, код %errorlevel%. Сделайте снимок этого окна и пришлите его.
echo Обходить запрет не нужно: сделаем другой вариант.
echo.
:end
pause
