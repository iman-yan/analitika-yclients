@echo off
chcp 65001 >nul
set "PYTHONUTF8=1"
cd /d "%~dp0"
title Build Analitika EXE

set "PYTHON_CMD="
where py >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=py -3"
if "%PYTHON_CMD%"=="" goto find_py
goto do_build

:find_py
where python >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=python"

:do_build
if "%PYTHON_CMD%"=="" goto no_python

echo Проверяю и устанавливаю PyInstaller, xlrd, openpyxl, tkinterdnd2, pillow, sv-ttk...
%PYTHON_CMD% -m pip install --upgrade pyinstaller xlrd openpyxl tkinterdnd2 pillow sv-ttk
if errorlevel 1 goto err_build

echo.
echo Собираю автономное приложение Аналитика.exe...
%PYTHON_CMD% -m PyInstaller --noconfirm --onefile --windowed --collect-all tkinterdnd2 --collect-all sv_ttk --icon "app_icon.ico" --add-data "app_icon.ico;." --name "Аналитика" "kpd_app.py"
if errorlevel 1 goto err_build

if not exist "dist\Аналитика.exe" goto err_build
copy /y "dist\Аналитика.exe" "Аналитика.exe" >nul
echo.
echo [ГОТОВО] Файл Аналитика.exe создан в текущей папке!
echo Временные папки build и dist можно удалить.
echo.
pause
exit /b 0

:no_python
echo [ОШИБКА] Python не найден. Установите Python с python.org.
pause
exit /b 1

:err_build
echo.
echo [ОШИБКА] Не удалось собрать .exe файл.
pause
exit /b 1
