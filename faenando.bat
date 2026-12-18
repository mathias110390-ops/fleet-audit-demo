@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ============================================================
echo  QUIEN ESTA PESCANDO AHORA (Global Fishing Watch, AIS)
echo  GFW publica con unos 3 dias de retraso.
echo ============================================================
set RS=Rscript
where Rscript >nul 2>nul || for /f "delims=" %%i in ('dir /b /s "C:\Program Files\R\Rscript.exe" 2^>nul') do set "RS=%%i"
set "D="
set /p "D=Cuantos dias mirar (Enter = 5): "
if "%D%"=="" set D=5
"%RS%" faenando_gfw.R %D%
if errorlevel 1 (
  echo.
  echo FALLO: revisa el mensaje de arriba.
  pause
  exit /b
)
for /f "delims=" %%f in ('dir /b /o-d "salida\gfw\Mapa_faenando_*.html" 2^>nul') do (start "" "salida\gfw\%%f" & goto :excel)
:excel
for /f "delims=" %%f in ('dir /b /o-d "salida\gfw\Faenando_*.xlsx" 2^>nul') do (start "" "salida\gfw\%%f" & goto :fin)
:fin
pause
