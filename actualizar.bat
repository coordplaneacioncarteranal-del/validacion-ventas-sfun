@echo off
chcp 65001 >nul
title Validacion de ventas pendientes - SFUN
cd /d "%~dp0"
echo ============================================================
echo   VALIDACION DE VENTAS "PENDIENTE DE VALIDACION" (SFUN)
echo   Biblia de productos + parametros SFUN + firma del cliente
echo ============================================================
if "%1"=="" (
  python extraer_y_validar.py --pedir-fechas
) else (
  python extraer_y_validar.py
)
if errorlevel 1 (
  echo [ERROR] Fallo la validacion. No se publica.
  exit /b 1
)
where git >nul 2>nul
if errorlevel 1 goto fin
git rev-parse --is-inside-work-tree >nul 2>nul
if errorlevel 1 goto fin
git remote get-url origin >nul 2>nul
if errorlevel 1 goto fin
echo Publicando en GitHub...
git add docs/index.html docs/data.js extraer_y_validar.py exportar_excel.py firmas_verificadas.json actualizar.bat README.md .gitignore
git commit -m "Actualizacion validacion %date% %time%" >nul 2>nul
git push origin HEAD
:fin
echo Listo. Abre docs\index.html para ver el tablero.
if "%1"=="" pause
