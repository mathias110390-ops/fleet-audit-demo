@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "RS="
where Rscript >nul 2>nul && set "RS=Rscript"
if not defined RS for /f "delims=" %%i in ('dir /b /ad /o-n "%ProgramFiles%\R\R-*" 2^>nul') do if not defined RS set "RS=%ProgramFiles%\R\%%i\bin\Rscript.exe"
if not defined RS for /f "delims=" %%i in ('dir /b /ad /o-n "%LOCALAPPDATA%\Programs\R\R-*" 2^>nul') do if not defined RS set "RS=%LOCALAPPDATA%\Programs\R\%%i\bin\Rscript.exe"
if not defined RS (echo No encuentro R instalado. & pause & exit /b)
if not exist "SIRENA.xlsx" (
  echo No hay SIRENA.xlsx: genero los datos ficticios de la demo...
  "%RS%" generar_datos_demo.R
  echo.
)
echo Calculando HP totales y categorias...
"%RS%" hp_totales.R
echo.
echo Corriendo la auditoria...
"%RS%" auditoria_PA.R
echo.
echo Limpiando las coordenadas de los lances...
"%RS%" limpiar_lances.R
echo.
echo Abriendo la carpeta de resultados...
start "" "%~dp0salida"
pause
