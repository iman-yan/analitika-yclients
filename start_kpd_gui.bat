@echo off
chcp 65001 >nul
set "PYTHONUTF8=1"
cd /d "%~dp0"
title Аналитика

set "PYTHON_CMD="
set "PYTHONW_CMD="

where py >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=py -3"

if "%PYTHON_CMD%"=="" goto check_python
goto check_pyw

:check_python
where python >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=python"

:check_pyw
where pyw >nul 2>nul
if not errorlevel 1 set "PYTHONW_CMD=pyw -3"

if "%PYTHONW_CMD%"=="" goto check_pythonw
goto verify_files

:check_pythonw
where pythonw >nul 2>nul
if not errorlevel 1 set "PYTHONW_CMD=pythonw"

:verify_files
if "%PYTHON_CMD%"=="" goto no_python
if not exist "kpd_app.py" goto no_script
if not exist "kpd_automation.py" goto no_core

%PYTHON_CMD% -c "import tkinter" >nul 2>nul
if errorlevel 1 goto no_tkinter

%PYTHON_CMD% -c "import xlrd, openpyxl, tkinterdnd2, PIL, sv_ttk" >nul 2>nul
if not errorlevel 1 goto launch_gui

echo Устанавливаю необходимые библиотеки (xlrd, openpyxl, tkinterdnd2, pillow, sv-ttk)...
%PYTHON_CMD% -m pip install --upgrade xlrd openpyxl tkinterdnd2 pillow sv-ttk
%PYTHON_CMD% -c "import xlrd, openpyxl" >nul 2>nul
if errorlevel 1 goto pip_error

:launch_gui
if "%PYTHONW_CMD%"=="" goto launch_console
start "" %PYTHONW_CMD% "kpd_app.py"
exit /b 0

:launch_console
%PYTHON_CMD% "kpd_app.py"
if errorlevel 1 pause
exit /b 0

:no_python
echo [ОШИБКА] Python не найден на компьютере.
echo Установите Python с сайта https://www.python.org/downloads/
echo При установке поставьте галочку "Add Python to PATH".
echo.
pause
exit /b 1

:no_tkinter
echo [ОШИБКА] В вашей сборке Python отсутствует модуль tkinter.
echo Переустановите Python с python.org, отметив компонент "tcl/tk and IDLE".
echo.
pause
exit /b 1

:no_script
echo [ОШИБКА] Не найден файл kpd_app.py в папке:
echo %cd%
echo.
pause
exit /b 1

:no_core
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
