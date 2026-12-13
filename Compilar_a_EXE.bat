@echo off
setlocal
title Compilar Inventario Automotriz a archivo .EXE
cd /d "%~dp0" || goto error
echo ========================================================
echo  Compilador a archivo .EXE con icono personalizado
echo ========================================================
echo.
echo 1. Verificando PyInstaller...
python -m PyInstaller --version >nul 2>&1
if errorlevel 1 (
    echo PyInstaller no esta instalado. Instalando...
    python -m pip install pyinstaller
    if errorlevel 1 goto error
)
echo.
echo 2. Compilando aplicacion a un solo archivo EXE...
python -m PyInstaller --noconsole --onefile --icon=icon.ico --add-data "icon.ico;." --hidden-import=pdf_export --hidden-import=database --hidden-import=importer --hidden-import=import_ui --hidden-import=openpyxl --hidden-import=xlrd --hidden-import=et_xmlfile --collect-all matplotlib main.py -n "Inventario Automotriz"
if errorlevel 1 goto error
if not exist "dist\Inventario Automotriz.exe" goto error
echo.
echo ========================================================
echo  Listo! El archivo ejecutable con icono fue creado en:
echo  dist\Inventario Automotriz.exe
echo ========================================================
echo Abre ese archivo manualmente cuando quieras ejecutar la aplicacion.
pause
exit /b 0

:error
echo.
echo ERROR: No se pudo crear el archivo ejecutable.
echo Revisa el mensaje anterior para ver la causa.
pause
exit /b 1
