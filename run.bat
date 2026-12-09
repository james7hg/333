@echo off
chcp 65001 >nul
title GSP Report Bot

cd /d "%~dp0"

if exist ".venv\Scripts\activate.bat" (
    call ".venv\Scripts\activate.bat"
) else (
    echo [ОШИБКА] Виртуальное окружение .venv не найдено.
    echo Запустите setup.bat для его создания.
    pause
    exit /b
)

echo Запуск бота...
python -m bot.main

echo.
echo Бот остановлен. Нажмите любую клавишу для выхода...
pause >nul