@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "RS="
where Rscript >nul 2>nul && set "RS=Rscript"
if not defined RS for /f "delims=" %%i in ('dir /b /ad /o-n "%ProgramFiles%\R\R-*" 2^>nul') do if not defined RS set "RS=%ProgramFiles%\R\%%i\bin\Rscript.exe"
if not defined RS for /f "delims=" %%i in ('dir /b /ad /o-n "%LOCALAPPDATA%\Programs\R\R-*" 2^>nul') do if not defined RS set "RS=%LOCALAPPDATA%\Programs\R\%%i\bin\Rscript.exe"
if not defined RS (echo No encuentro R instalado. & pause & exit /b)
echo ============================================================
echo  PATRON DE COMPORTAMIENTO DE LA FLOTA (paso 3)
echo  Usa los datos de la ultima corrida de correr.bat
echo ============================================================
echo.
"%RS%" patron_flota.R
echo.
echo Abriendo la carpeta del patron...
start "" "%~dp0salida\patron"
pause
