@echo off
chcp 65001 >nul
title Установка и запуск GSP Report Bot

cd /d "%~dp0"

echo ===================================================
echo   УСТАНОВКА ЗАВИСИМОСТЕЙ И ЗАПУСК БОТА
echo ===================================================
echo.

python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ОШИБКА] Python не найден в системе!
    pause
    exit /b
)

if not exist ".venv" (
    echo [1/3] Создаем виртуальное окружение...
    python -m venv .venv
)

echo [2/3] Установка зависимостей...
call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
pip install -r requirements.txt

if %errorlevel% neq 0 (
    echo [ОШИБКА] Не удалось установить зависимости.
    pause
    exit /b
)

if not exist ".env" (
    echo.
    echo [!] Файл .env не найден. Создаем из шаблона...
    copy ".env.example" ".env" >nul
    echo Открываем Блокнот. Впишите BOT_TOKEN и ALLOWED_USER_IDS, затем сохраните.
    start notepad .env
    echo.
    echo После заполнения нажмите любую клавишу, чтобы запустить бота...
    pause >nul
)

echo [3/3] Запуск бота...
python -m bot.main

echo.
echo Бот остановлен.
pause