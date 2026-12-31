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
"%PY%" -c "import win32com.client, PIL" >nul 2>&1
if errorlevel 1 (
    echo Установка pywin32 и Pillow...
    "%PY%" -m pip install --upgrade pip
    "%PY%" -m pip install pywin32 Pillow || goto fail
)
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\InDesign AI Studio.lnk'); $s.TargetPath=(Join-Path (Get-Location) '.venv\Scripts\pythonw.exe'); $s.Arguments='studio.py'; $s.WorkingDirectory=(Get-Location).Path; $s.Save()"
if errorlevel 1 goto fail
echo Ярлык «InDesign AI Studio» создан на рабочем столе.
echo Запуск: ярлык на рабочем столе или 03_start.cmd.
goto end
:broken
echo.
echo Не удалось запустить %PY%.
echo Закройте InDesign AI Studio, удалите папку .venv в папке программы и повторите запуск 02_install.cmd.
goto end
:fail
echo.
echo Установка не завершена. Проверьте подключение к интернету и повторите запуск 02_install.cmd.
:end
pause
