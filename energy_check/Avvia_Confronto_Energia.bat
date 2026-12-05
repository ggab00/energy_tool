@echo off
REM ===============================================================
REM Confronto Forniture Energia - Avvio (doppio clic)
REM La prima volta lancia Setup_Iniziale.bat
REM ===============================================================
cd /d "%~dp0"
set "VENV_DIR=%LOCALAPPDATA%\EnergyCheck\venv"
if not exist "%VENV_DIR%\Scripts\python.exe" (
    echo [ERRORE] Ambiente Python non trovato: lancia prima Setup_Iniziale.bat
    pause
    exit /b 1
)
title Confronto Forniture Energia - server attivo
echo.
echo   Confronto Forniture Energia: il browser si apre a breve.
echo   Per chiudere l'app chiudi questa finestra o premi CTRL+C.
echo.
"%VENV_DIR%\Scripts\python.exe" launcher.py
if errorlevel 1 (
    echo [ERRORE] L'applicazione si e' chiusa con errore: copia il messaggio qui sopra.
    pause
)
