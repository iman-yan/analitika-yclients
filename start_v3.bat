@echo off
chcp 65001 >nul
set "PYTHONUTF8=1"
set "PYTHONDONTWRITEBYTECODE=1"
cd /d "%~dp0"
title Аналитика YCLIENTS v 3.2

where python >nul 2>nul
if errorlevel 1 goto try_py
python "%~dp0kpd_app_v3.py" --launch
if errorlevel 1 pause
exit /b 0

:try_py
where py >nul 2>nul
if errorlevel 1 goto no_python
py -3 "%~dp0kpd_app_v3.py" --launch
if errorlevel 1 pause
exit /b 0

:no_python
echo [ОШИБКА] Python не найден в PATH.
echo Установите Python 3.10+ с https://www.python.org/downloads/ и отметьте "Add Python to PATH".
pause
exit /b 1
