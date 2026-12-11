@echo off
setlocal EnableDelayedExpansion
title Настройка GSP Report Bot
cd /d "%~dp0"

echo ===================================================
echo   НАСТРОЙКА БОТА (файл .env)
echo ===================================================
echo.

if not exist ".env" (
    if not exist ".env.example" (
        echo [ОШИБКА] Нет ни .env, ни .env.example.
        pause
        exit /b 1
    )
    copy ".env.example" ".env" >nul
    echo Создан новый .env из шаблона.
    echo.
)

:menu
echo.
echo Что настроить?
echo   1 - Токен бота (BOT_TOKEN)
echo   2 - Доступ по Telegram ID (ALLOWED_USER_IDS)
echo   3 - Открыть .env в Блокноте
echo   4 - Показать текущие значения
echo   0 - Выход
echo.
set "choice="
set /p "choice=Номер пункта: "

if "%choice%"=="1" goto set_token
if "%choice%"=="2" goto set_ids
if "%choice%"=="3" goto open_notepad
if "%choice%"=="4" goto show_current
if "%choice%"=="0" goto done
echo Не понял выбор, попробуйте ещё раз.
goto menu

:set_token
echo.
echo Токен выдаёт @BotFather в Telegram: /newbot или /token.
echo Формат: 123456789:AAH-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx
echo.
set "token="
set /p "token=Вставьте токен: "
if "%token%"=="" (
    echo Пустое значение - токен не изменён.
    goto menu
)
call :write_value BOT_TOKEN "%token%"
echo Токен сохранён.
goto menu

:set_ids
echo.
echo Свой Telegram ID можно узнать у @userinfobot.
echo Несколько ID через запятую, например: 123456789,987654321
echo Пусто = доступ всем (небезопасно).
echo.
set "ids="
set /p "ids=Ваш Telegram ID: "
call :write_value ALLOWED_USER_IDS "%ids%"
echo Сохранено.
goto menu

:open_notepad
start notepad .env
echo Открыл .env в Блокноте.
goto menu

:show_current
echo.
echo --- текущие значения ---
for /f "usebackq tokens=1,* delims==" %%a in (".env") do (
    set "key=%%a"
    set "val=%%b"
    if not "!key:~0,1!"=="#" if not "!key!"=="" (
        if /i "!key!"=="BOT_TOKEN" (
            if "!val!"=="" (echo BOT_TOKEN = пусто) else (echo BOT_TOKEN = !val:~0,8!... скрыт)
        ) else (
            echo !key! = !val!
        )
    )
)
echo ------------------------
goto menu

:done
echo.
echo Готово. Запуск бота - run.bat или ярлык на рабочем столе.
timeout /t 3 >nul
exit /b 0

REM ---- запись ключа в .env, существующая строка заменяется ----
:write_value
set "key=%~1"
set "val=%~2"
set "tmpfile=%TEMP%\gsp_env_%RANDOM%%RANDOM%.tmp"
break>"%tmpfile%"
set "found="
for /f "usebackq delims=" %%L in (".env") do (
    set "row=%%L"
    for /f "tokens=1 delims==" %%K in ("%%L") do (
        if /i "%%K"=="%key%" (
            echo %key%=%val%>>"%tmpfile%"
            set "found=1"
        ) else (
            echo %%L>>"%tmpfile%"
        )
    )
)
if not defined found echo %key%=%val%>>"%tmpfile%"
move /y "%tmpfile%" ".env" >nul
exit /b 0
