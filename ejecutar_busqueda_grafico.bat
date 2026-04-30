@echo off
setlocal
if "%~1"=="" (
  echo Uso: %~nx0 ^<graphic_id^>
  echo Ejemplo: %~nx0 12345
  exit /b 1
)
python "%~dp0buscar_referencias_grafico.py" %1
if errorlevel 1 (
  echo.
  echo El proceso terminó con error.
  exit /b %errorlevel%
)
echo.
echo Listo. Se genero: "%~dp0grafico_referencias.txt"
