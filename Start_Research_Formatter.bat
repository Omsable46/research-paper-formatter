@echo off
setlocal
title Research Paper Formatter

cd /d "%~dp0"
set "ROOT=%~dp0"
set "BACKEND=%ROOT%backend"
set "VENV=%BACKEND%\.venv-windows"

echo.
echo ==========================================
echo       RESEARCH PAPER FORMATTER
echo ==========================================
echo.

if not exist "%ROOT%frontend\dist\index.html" (
    echo ERROR: Frontend production build not found.
    echo Please build the frontend first.
    pause
    exit /b 1
)

where py >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python Launcher not found.
    echo Install Python 3.12 for Windows and try again.
    pause
    exit /b 1
)

py -3.12 --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python 3.12 is required.
    echo Install Python 3.12 for Windows and try again.
    pause
    exit /b 1
)

if not exist "%VENV%\Scripts\python.exe" (
    echo Creating Python environment...
    py -3.12 -m venv "%VENV%"
    if errorlevel 1 goto error
)

if not exist "%VENV%\.dependencies-installed" (
    echo Installing backend dependencies...
    "%VENV%\Scripts\python.exe" -m pip install --upgrade pip
    if errorlevel 1 goto error

    "%VENV%\Scripts\python.exe" -m pip install -r "%BACKEND%\requirements.txt"
    if errorlevel 1 goto error

    echo installed>"%VENV%\.dependencies-installed"
)

echo.
echo Checking optional components...

where ollama >nul 2>&1
if errorlevel 1 (
    echo WARNING: Ollama not installed. Local AI features unavailable.
) else (
    ollama list 2>nul | findstr /i "qwen2.5:3b" >nul
    if errorlevel 1 (
        echo WARNING: qwen2.5:3b model unavailable. AI features may not work.
    ) else (
        echo Ollama model detected.
    )
)

if exist "%PROGRAMFILES%\LibreOffice\program\soffice.exe" (
    echo LibreOffice detected.
) else if exist "%PROGRAMFILES(X86)%\LibreOffice\program\soffice.exe" (
    echo LibreOffice detected.
) else (
    where soffice >nul 2>&1
    if errorlevel 1 echo WARNING: LibreOffice not found. PDF features may be unavailable.
)

echo.
echo Starting Research Paper Formatter...
start "Research Paper Formatter Backend" cmd /k ""%VENV%\Scripts\python.exe" -m uvicorn --app-dir "%BACKEND%" app.main:app --host 127.0.0.1 --port 8000"

echo Waiting for server...
timeout /t 5 /nobreak >nul

start "" "http://127.0.0.1:8000/"

echo.
echo Application launched.
echo Keep the backend terminal open while using the application.
exit /b 0

:error
echo.
echo ERROR: Setup failed. Check the messages above.
pause
exit /b 1
