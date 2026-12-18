@echo off
cd /d "%~dp0"
set RS=Rscript
where Rscript >nul 2>nul || for /f "delims=" %%i in ('dir /b /s "C:\Program Files\R\Rscript.exe" 2^>nul') do set "RS=%%i"
"%RS%" guardar_token_gfw.R
pause
