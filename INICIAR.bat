@echo off
cd /d "%~dp0"
title Portal de consumo Starlink
where py >nul 2>nul
if %errorlevel%==0 (
  py servidor.py
) else (
  python servidor.py
)
echo.
echo El portal se detuvo. Si hubo un error copia el mensaje de arriba.
pause
