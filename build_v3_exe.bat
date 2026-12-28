@echo off
chcp 65001 >nul
set "PYTHONUTF8=1"
cd /d "%~dp0"
title Build Analitika v 3.2.8 EXE

set "PYTHON_CMD="
where python >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=python"
if "%PYTHON_CMD%"=="" goto try_py
goto do_build

:try_py
where py >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=py -3"

:do_build
if "%PYTHON_CMD%"=="" goto no_python

echo Проверяю и устанавливаю PyInstaller, xlrd, openpyxl, pillow, pywebview...
%PYTHON_CMD% -m pip install --upgrade pyinstaller xlrd openpyxl pillow pywebview
if errorlevel 1 goto err_build

echo.
echo Собираю автономное приложение Аналитика.exe (v 3.2.8)...
%PYTHON_CMD% -m PyInstaller --noconfirm --onefile --windowed --collect-all webview --icon "app_icon.ico" --add-data "app_icon.ico;." --add-data "ui_v3;ui_v3" --name "Аналитика" "kpd_app_v3.py"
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
echo [ОШИБКА] Python не найден. Установите Python 3.10+ с python.org.
pause
exit /b 1

:err_build
echo.
echo [ОШИБКА] Не удалось собрать .exe файл.
pause
exit /b 1
