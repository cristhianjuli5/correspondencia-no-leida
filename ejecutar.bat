@echo off
chcp 65001 >nul
cd /d "%~dp0"
python -c "import openpyxl, playwright, xlrd" >nul 2>&1
if errorlevel 1 (
    echo Instalando requisitos ^(solo tarda la primera vez^)...
    python -m pip install --quiet openpyxl playwright xlrd
    python -m playwright install chromium
)
echo.
set /p ARCHIVO=Arrastra aqui el Excel con los nombres y presiona Enter:
set "ARCHIVO=%ARCHIVO:"=%"
python phidias_no_leidos.py "%ARCHIVO%"
echo.
pause
