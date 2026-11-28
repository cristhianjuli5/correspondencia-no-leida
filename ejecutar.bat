@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Instalando/verificando requisitos (solo tarda la primera vez)...
python -m pip install --quiet openpyxl playwright xlrd
python -m playwright install chromium
echo.
set /p ARCHIVO=Arrastra aqui el Excel con los nombres y presiona Enter:
set "ARCHIVO=%ARCHIVO:"=%"
python phidias_no_leidos.py "%ARCHIVO%"
echo.
pause
