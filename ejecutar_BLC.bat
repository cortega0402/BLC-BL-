@echo off
REM Ruta de destino del archivo .py
set DESTINO=C:\Desarrollos\py\BLC\process_blc.py

REM URL del archivo en el servidor
set URL=http://fe.fundauna.org/resources/CT/process_blc.py

echo =====================================
echo Omitiendo descarga (Ejecucion Local)
echo =====================================

REM curl -s -o "%DESTINO%" %URL%

if exist "%DESTINO%" (
    echo.
    echo ==========================
    echo Ejecutando el programa...
    echo ==========================
    py "%DESTINO%"
    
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
) else (
    echo.
    echo ****************************************
    echo Error: no se pudo descargar el archivo.
    echo ****************************************
)

echo.
pause
