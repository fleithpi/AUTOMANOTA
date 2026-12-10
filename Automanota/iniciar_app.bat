@echo off
title AutomaNota Web
cd /d "%~dp0"
echo Iniciando AutomaNota Web...
echo.
where python >nul 2>nul
if %errorlevel%==0 (
    python app.py
    goto :fim
)
where py >nul 2>nul
if %errorlevel%==0 (
    py -3 app.py
    goto :fim
)
if exist "%LocalAppData%\Programs\Python\Python312\python.exe" (
    "%LocalAppData%\Programs\Python\Python312\python.exe" app.py
    goto :fim
)
echo [ERRO] Python nao encontrado no sistema.
:fim
echo.
pause
