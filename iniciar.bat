@echo off
rem ============================================================================
rem  ABET - EPIS UCSM : arranque con 1 clic (doble clic en este archivo).
rem  1ra vez: descarga un Python portable y las librerias DENTRO de la carpeta
rem  "python" del proyecto (necesita internet esa vez; no instala nada en Windows
rem  ni pide permisos de administrador). Luego solo arranca y abre el navegador.
rem  Para reinstalar desde cero: borra la carpeta "python" y vuelve a abrir esto.
rem ============================================================================
setlocal
cd /d "%~dp0"
title ABET - EPIS UCSM

set "PY_VER=3.12.10"
set "PY_DIR=%~dp0python"
set "PY=%PY_DIR%\python.exe"

if exist "%PY%" goto librerias

echo [1/3] Descargando Python %PY_VER% portable, solo la primera vez...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$ErrorActionPreference='Stop'; $ProgressPreference='SilentlyContinue'; [Net.ServicePointManager]::SecurityProtocol='Tls12';" ^
  "$zip=Join-Path $env:TEMP 'abet_python.zip';" ^
  "Invoke-WebRequest 'https://www.python.org/ftp/python/%PY_VER%/python-%PY_VER%-embed-amd64.zip' -OutFile $zip;" ^
  "Expand-Archive -Force $zip '%PY_DIR%'; Remove-Item $zip;" ^
  "$pth=Get-ChildItem '%PY_DIR%\python*._pth' | Select-Object -First 1;" ^
  "(Get-Content $pth.FullName) -replace '^#\s*import site','import site' | Set-Content $pth.FullName;" ^
  "Add-Content $pth.FullName '..';" ^
  "Invoke-WebRequest 'https://bootstrap.pypa.io/get-pip.py' -OutFile '%PY_DIR%\get-pip.py'"
if errorlevel 1 goto error

echo [2/3] Instalando pip...
"%PY%" "%PY_DIR%\get-pip.py" --no-warn-script-location
if errorlevel 1 goto error

:librerias
rem Instala/actualiza las librerias solo si requirements.txt cambio desde la ultima vez.
fc /b "requirements.txt" "%PY_DIR%\requirements.instalado" >nul 2>&1
if not errorlevel 1 goto arrancar
echo [3/3] Instalando librerias de Python...
"%PY%" -m pip install --disable-pip-version-check --no-warn-script-location -r "requirements.txt"
if errorlevel 1 goto error
copy /y "requirements.txt" "%PY_DIR%\requirements.instalado" >nul

:arrancar
echo.
echo Iniciando ABET en http://localhost:8000  ^(cierra esta ventana o Ctrl+C para detenerlo^)
"%PY%" main.py
echo.
pause
exit /b 0

:error
echo.
echo *** Algo fallo. Revisa tu conexion a internet y vuelve a abrir iniciar.bat.
echo *** Si el problema sigue, borra la carpeta "python" y vuelve a intentarlo.
pause
exit /b 1
