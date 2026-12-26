@echo off
chcp 65001 >nul
title Orbitae Speculator
echo ========================================
echo        Orbitae Speculator
echo ========================================
echo.

REM Verifie Python
python --version >nul 2>&1
if errorlevel 1 (
    echo ERREUR : Python n'est pas installe ou pas dans le PATH.
    echo Telecharge-le sur https://www.python.org/downloads/
    echo Coche bien "Add Python to PATH" pendant l'installation.
    pause
    exit /b 1
)

echo Installation / mise a jour des dependances...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

if errorlevel 1 (
    echo.
    echo ERREUR pendant l'installation des dependances.
    pause
    exit /b 1
)

echo.
echo Lancement de l'application...
echo Une page va s'ouvrir dans ton navigateur.
echo Pour arreter : ferme cette fenetre ou appuie sur Ctrl+C
echo.

python -m streamlit run app.py

pause
