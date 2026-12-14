@echo off
REM Arrastra uno o varios videos (o una carpeta) sobre este archivo.
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
if "%~1"=="" (
  echo Arrastra tus videos MP4 encima de este archivo para comprimirlos.
  pause
  exit /b
)
python "%~dp0compresor_mp4.py" %*
echo.
pause
