@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" (
    echo Создание окружения Python .venv...
    py -3.14 -m venv .venv
)
if not exist "%PY%" goto broken
"%PY%" -c "import sys" >nul 2>&1 || goto broken
"%PY%" -c "import win32com.client" >nul 2>&1
if errorlevel 1 (
    echo Установка pywin32...
    "%PY%" -m pip install --upgrade pip
    "%PY%" -m pip install pywin32 || goto fail
)
"%PY%" check.py
if errorlevel 1 goto fail
goto end
:broken
echo.
echo Не удалось запустить %PY%.
echo Закройте InDesign AI Studio, удалите папку .venv в папке программы и повторите запуск 01_check.cmd.
goto end
:fail
echo.
echo Проверка не завершена. Закройте InDesign AI Studio и повторите запуск 01_check.cmd;
echo если ошибка повторится, удалите папку .venv и запустите 02_install.cmd.
:end
pause
