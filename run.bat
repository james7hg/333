@echo off
title GSP Report Bot

cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [ОШИБКА] Виртуальное окружение не найдено. Запустите setup.bat.
    pause
    exit /b 1
)

echo Запуск бота...
".venv\Scripts\python.exe" -m bot.main

echo.
echo Бот остановлен. Нажмите любую клавишу для выхода...
pause >nul
