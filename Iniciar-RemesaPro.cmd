@echo off
setlocal
title RemesaPro
pushd "%~dp0" || exit /b 1
if exist ".venv\Scripts\python.exe" goto comprobar
where py >nul 2>nul
if errorlevel 1 goto python
py -3 -m venv .venv || goto error
goto comprobar

:python
python -m venv .venv || goto error

:comprobar
".venv\Scripts\python.exe" -c "import tkinter" || goto error
".venv\Scripts\python.exe" -c "import pandas, openpyxl, pypdf" >nul 2>nul
if not errorlevel 1 goto abrir
echo Preparando las dependencias de RemesaPro en esta carpeta. Se requiere Internet.
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r requirements.txt || goto error

:abrir
".venv\Scripts\python.exe" process_remesa.py || goto error
popd
exit /b 0

:error
echo.
echo No se pudo abrir RemesaPro. Revisa el mensaje anterior y la guia INICIO.md.
echo Se recomienda Python 3.13 con Tkinter. Comprueba los permisos de esta carpeta.
popd
pause
exit /b 1
