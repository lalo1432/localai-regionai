@echo off
REM Boton manual: revisa novedades y, si hay, rearma LocalAI y RegionAI.
REM Para forzar el rearmado: ACTUALIZAR.bat --modo forzar
chcp 65001 >nul
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
where py >nul 2>nul
if %errorlevel%==0 (
  py -3 actualizar.py %*
) else (
  python actualizar.py %*
)
echo.
pause
