#### `ejecutar_prueba.bat`
```bat
@echo off
chcp 65001 >nul
title Auditoria Calidad de Datos ERP - Demo Portafolio

echo ==================================================
echo   AUDITORIA CALIDAD DE DATOS ERP (DEMO)
echo ==================================================
echo.
echo   1. Regenerar lote ERP y ejecutar auditoria
echo   2. Abrir Excel de hallazgos
echo   3. Abrir JSON de hallazgos
echo   4. Correr pruebas unitarias (pytest)
echo.
set /p opcion="Elige una opcion (1, 2, 3 o 4): "

if "%opcion%"=="1" (
    python "%~dp0generar_datos_demo.py"
    python -m src.main
) else if "%opcion%"=="2" (
    start "" "%~dp0output_demo\Auditoria_Calidad_ERP.xlsx"
) else if "%opcion%"=="3" (
    start notepad "%~dp0output_demo\hallazgos_auditoria.json"
) else if "%opcion%"=="4" (
    python -m pytest -v
) else (
    echo Opcion no valida.
)

echo.
pause