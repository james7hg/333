@echo off
title Установка и запуск GSP Report Bot

cd /d "%~dp0"

echo ===================================================
echo   УСТАНОВКА ЗАВИСИМОСТЕЙ И ЗАПУСК БОТА
echo ===================================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo [ОШИБКА] Python не найден в системе.
    pause
    exit /b 1
)

if not exist ".venv" (
    echo [1/3] Создаём виртуальное окружение...
    python -m venv .venv
    if errorlevel 1 (
        echo [ОШИБКА] Не удалось создать .venv.
        pause
        exit /b 1
    )
)

echo [2/3] Устанавливаем зависимости...
call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
pip install -r requirements.txt
if errorlevel 1 (
    echo [ОШИБКА] Не удалось установить зависимости.
    pause
    exit /b 1
)

if not exist ".env" (
    echo.
    echo [!] Файл .env не найден. Создаём из шаблона...
    copy ".env.example" ".env" >nul
    echo Откройте .env и заполните BOT_TOKEN и ALLOWED_USER_IDS.
    start notepad .env
    echo.
    echo Сохраните файл и нажмите любую клавишу, чтобы запустить бота...
    pause >nul
)

echo [3/3] Запуск бота...
".venv\Scripts\python.exe" -m bot.main

echo.
echo Бот остановлен.
pause
