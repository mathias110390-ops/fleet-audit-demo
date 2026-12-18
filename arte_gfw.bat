@echo off
cd /d "%~dp0"
set RS=Rscript
where Rscript >nul 2>nul || for /f "delims=" %%i in ('dir /b /s "C:\Program Files\R\Rscript.exe" 2^>nul') do set "RS=%%i"
set /p "B=Buque (Enter = DEMO ALBACORA): "
if "%B%"=="" set B=DEMO ALBACORA
set /p "M=Matricula (Enter = DEMO-PE-0001): "
if "%M%"=="" set M=DEMO-PE-0001
"%RS%" arte_gfw.R "%B%" "%M%"
pause
