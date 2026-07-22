@echo off
REM Ruta de destino del archivo .py
set DESTINO=C:\Desarrollos\py\BLC\verificacionFinal.py

REM URL del archivo en el servidor
set URL=http://fe.fundauna.org/resources/CT/verificacionFinal.py

echo =====================================
echo Omitiendo descarga (Ejecucion Local)
echo =====================================

REM curl -s -o "%DESTINO%" %URL%

if not exist "%DESTINO%" (
    echo.
    echo ****************************************
    echo Error: no se pudo encontrar el archivo %DESTINO%.
    echo ****************************************
    echo.
    pause
    exit /b 1
)

echo.
echo ==========================
echo Ejecutando el programa...
echo ==========================

set "ARCHIVO_VERIFICAR="
for /f "delims=" %%i in ('dir "04-BLC-ecommerce-generado\BLC-*.txt" /b /o-d /t:w 2^>nul') do (
    if not defined ARCHIVO_VERIFICAR set "ARCHIVO_VERIFICAR=04-BLC-ecommerce-generado\%%i"
)

if not "%ARCHIVO_VERIFICAR%"=="" (
    echo Verificando archivo: "%ARCHIVO_VERIFICAR%"
    py "%DESTINO%" "%ARCHIVO_VERIFICAR%"
) else (
    echo No se encontraron archivos BLC en 04-BLC-ecommerce-generado.
)

if %ERRORLEVEL%==0 (
    echo.
    echo =====================================
    echo El programa se ha ejecutado correctamente.
    echo =====================================
) else (
    echo.
    echo ****************************************
    echo Hubo un error durante la ejecución del programa.
    echo ****************************************
)

echo.
pause
