@echo off
REM ==========================================================
REM  FAI / SPC PDF Data Extractor - double-click to start
REM  First run: creates .venv and installs packages (a few minutes)
REM ==========================================================
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [1/2] Creating Python virtual environment .venv ...
    python -m venv .venv
    if errorlevel 1 (
        echo.
        echo Python was not found. Please install Python 3.11 or newer from
        echo https://www.python.org/downloads/  and tick "Add python.exe to PATH".
        pause
        exit /b 1
    )
    echo [2/2] Installing packages, please wait ...
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 (
        echo Package installation failed. Check the internet connection and try again.
        pause
        exit /b 1
    )
)

echo.
echo Starting the app. The browser will open http://localhost:8501
echo Keep this window open while using the app. Close it to stop the app.
echo.
start "" /min cmd /c "timeout /t 5 /nobreak >nul & start http://localhost:8501"
".venv\Scripts\python.exe" -m streamlit run app.py
pause
