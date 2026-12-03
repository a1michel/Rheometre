@echo off
setlocal
cd /d "%~dp0"

echo.
echo === Visualiseur Rheometre ===
echo.

set "PYTHON="
where py >nul 2>nul
if not errorlevel 1 (
    set "PYTHON=py -3"
) else (
    where python >nul 2>nul
    if not errorlevel 1 (
        set "PYTHON=python"
    )
)

if "%PYTHON%"=="" (
    echo ERREUR : Python 3 n'est pas installe ou n'est pas dans PATH.
    echo Installez Python depuis https://www.python.org/downloads/
    echo Cochez l'option "Add python.exe to PATH" pendant l'installation.
    echo.
    pause
    exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
    echo Creation de l'environnement Python...
    %PYTHON% -m venv .venv
    if errorlevel 1 (
        echo ERREUR : impossible de creer l'environnement virtuel.
        pause
        exit /b 1
    )
)

echo Verification des dependances...
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo ERREUR : l'installation des dependances a echoue.
    echo Verifiez votre connexion Internet et relancez le fichier batch.
    echo.
    pause
    exit /b 1
)

echo.
echo Demarrage de l'application...
echo Adresse : http://127.0.0.1:8050
echo.

timeout /t 2 /nobreak >nul
start "" "http://127.0.0.1:8050"
".venv\Scripts\python.exe" app.py

if errorlevel 1 (
    echo.
    echo L'application s'est arretee avec une erreur.
    pause
)

endlocal