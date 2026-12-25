@echo off
REM Elige el Python a usar y lo deja en la variable PY (lo llaman los demas .bat).
REM 1) el Python portatil de la carpeta python\ (no hace falta instalar nada)
REM 2) si la carpeta python\ todavia no tiene python.exe, lo prepara una sola vez (baja 11 MB de python.org)
REM 3) si esta carpeta es solo una actualizacion (sin python\ ni trabajo\), el portatil de la instalacion que ya se usa
REM 4) si no hay portatil, el Python instalado en la PC
set PY=
if exist "%~dp0python\python.exe" goto portatil
if exist "%~dp0python\Lib\site-packages" (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0preparar_python.ps1"
  if exist "%~dp0python\python.exe" goto portatil
)
if exist "%~dp0trabajo" goto delapc
if not "%~1"=="" if exist "%~1\python\python.exe" set PY="%~1\python\python.exe"
for %%D in ("%~dp0..\Sistema_web" "C:\Certificaciones\Sistema_web" "%USERPROFILE%\Desktop\Sistema_web" "%USERPROFILE%\Escritorio\Sistema_web") do if not defined PY if exist "%%~fD\trabajo" if exist "%%~fD\python\python.exe" set PY="%%~fD\python\python.exe"
pushd "%~dp0.."
for /d %%D in (*) do if not defined PY if exist "%%~fD\trabajo" if exist "%%~fD\python\python.exe" set PY="%%~fD\python\python.exe"
popd
if defined PY goto :eof
:delapc
python --version >nul 2>nul && set "PY=python"
if not defined PY py --version >nul 2>nul && set "PY=py"
goto :eof
:portatil
set PY="%~dp0python\python.exe"
goto :eof
