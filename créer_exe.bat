@echo off
setlocal

REM -------- CONFIG --------
set "PYTHON_SCRIPT=main.py"
set "NAME=Charges Orbe V13"
set "ICON=%~dp0assets\logo.ico"
set "FOLDER=%~dp0"

REM -------- BUILD --------
cd /d "%FOLDER%"

REM (optionnel) Vérifier PyInstaller installé
pyinstaller --version >nul 2>&1 || (
  echo PyInstaller non trouve. Installe-le avec:  pip install pyinstaller
  pause
  exit /b 1
)

pyinstaller ^
  --name "%NAME%" ^
  --onefile ^
  --noconsole ^
  --icon "%ICON%" ^
  --add-data "assets;assets" ^
  "%PYTHON_SCRIPT%"

REM -------- RESULTAT --------
echo --------------------------------------
echo Compilation terminee !
echo L'executable: "dist\%NAME%.exe"
pause
