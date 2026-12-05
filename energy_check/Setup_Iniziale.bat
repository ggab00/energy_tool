@echo off
REM ===============================================================
REM Confronto Forniture Energia - Setup iniziale (UNA VOLTA SOLA)
REM L'ambiente Python viene creato in una cartella CORTA fuori dal
REM progetto (%LOCALAPPDATA%\EnergyCheck\venv): in percorsi lunghi,
REM come le cartelle OneDrive, Windows blocca l'installazione.
REM ===============================================================
cd /d "%~dp0"
set "BASE_DIR=%LOCALAPPDATA%\EnergyCheck"
set "VENV_DIR=%BASE_DIR%\venv"
echo.
echo   Confronto Forniture Energia - Setup iniziale
echo   Ambiente Python in: %VENV_DIR%
echo.
where python >nul 2>nul
if errorlevel 1 (
    echo [ERRORE] Python non trovato nel PATH.
    pause
    exit /b 1
)
python --version
if exist "%VENV_DIR%\Scripts\python.exe" (
    echo [1/3] Ambiente virtuale gia' esistente.
) else (
    echo [1/3] Creazione ambiente virtuale ...
    if not exist "%BASE_DIR%" mkdir "%BASE_DIR%"
    python -m venv "%VENV_DIR%"
    if errorlevel 1 (
        echo [ERRORE] Creazione dell'ambiente virtuale fallita.
        pause
        exit /b 1
    )
)
call "%VENV_DIR%\Scripts\activate.bat"
echo [2/3] Aggiornamento pip ...
python -m pip install --upgrade pip --quiet
echo [3/3] Installazione dipendenze, puo' richiedere qualche minuto ...
python -m pip install -r requirements.txt
if errorlevel 1 (
    echo [ERRORE] Installazione fallita: controlla la connessione e riprova.
    pause
    exit /b 1
)
echo.
echo   SETUP COMPLETATO: avvia l'app con Avvia_Confronto_Energia.bat
pause
