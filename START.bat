@echo off
chcp 65001 >nul
title Zapolnenie svodnoy tablicy - lokalnyy server
cd /d "%~dp0"

echo.
echo   Zapusk lokalnogo servera...
echo   Adres: http://127.0.0.1:5000
echo   Dannye ne pokidayut etot kompyuter.
echo.

where python >nul 2>nul
if errorlevel 1 (
  echo   [OSHIBKA] Python ne nayden v PATH.
  echo   Ustanovite Python 3.10+ i povtorite zapusk.
  echo.
  pause
  exit /b 1
)

python -c "import flask, openpyxl, markdown" 2>nul
if errorlevel 1 (
  echo   Ustanavlivayu zavisimosti ^(flask, openpyxl, markdown^)...
  python -m pip install --quiet flask openpyxl markdown
  if errorlevel 1 (
    echo   [OSHIBKA] Ne udalos ustanovit zavisimosti.
    pause
    exit /b 1
  )
)

python app.py

echo.
echo   Server ostanovlen.
pause
