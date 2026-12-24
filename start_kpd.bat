@echo off
chcp 65001 >nul
set "PYTHONUTF8=1"
cd /d "%~dp0"
title Аналитика (консоль)

set "PYTHON_CMD="
where py >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=py -3"
if "%PYTHON_CMD%"=="" goto find_py
goto check_files

:find_py
where python >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=python"

:check_files
if "%PYTHON_CMD%"=="" goto no_python
if not exist "kpd_automation.py" goto no_script

%PYTHON_CMD% -c "import xlrd, openpyxl" >nul 2>nul
if not errorlevel 1 goto run_script

echo Устанавливаю библиотеки xlrd и openpyxl...
%PYTHON_CMD% -m pip install --upgrade xlrd openpyxl
if errorlevel 1 goto pip_error

:run_script
%PYTHON_CMD% "kpd_automation.py"
echo.
pause
exit /b 0

:no_python
echo [ОШИБКА] Python не найден на компьютере.
echo Установите Python с сайта https://www.python.org/downloads/
echo При установке поставьте галочку "Add Python to PATH".
echo.
pause
exit /b 1

:no_script
echo [ОШИБКА] Не найден файл kpd_automation.py в папке:
echo %cd%
echo.
pause
exit /b 1

:pip_error
echo.
echo [ОШИБКА] Не удалось установить библиотеки xlrd и openpyxl.
echo Проверьте подключение к интернету.
echo.
pause
exit /b 1
