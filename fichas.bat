@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "RS="
where Rscript >nul 2>nul && set "RS=Rscript"
if not defined RS for /f "delims=" %%i in ('dir /b /ad /o-n "%ProgramFiles%\R\R-*" 2^>nul') do if not defined RS set "RS=%ProgramFiles%\R\%%i\bin\Rscript.exe"
if not defined RS for /f "delims=" %%i in ('dir /b /ad /o-n "%LOCALAPPDATA%\Programs\R\R-*" 2^>nul') do if not defined RS set "RS=%LOCALAPPDATA%\Programs\R\%%i\bin\Rscript.exe"
if not defined RS (echo No encuentro R instalado. & pause & exit /b)
echo ============================================================
echo  FICHAS POR BUQUE
echo  Usa los datos de la ultima corrida de correr.bat
echo ============================================================
echo  De que barcos quieres las fichas?
echo   - Escribe los nombres separados por coma  (ej: DEMO ALBACORA, DEMO MARLIN)
echo   - Escribe una flota                       (LL, PO o CA)
echo   - O deja vacio y pulsa Enter para TODOS
echo.
set "BUQUES="
set /p "BUQUES=> "
echo.
"%RS%" fichas_buques.R "%BUQUES%"
echo.
echo Abriendo la carpeta de fichas...
start "" "%~dp0fichas"
pause
