@echo off
setlocal
cd /d "%~dp0"

set "PYTHON=%LocalAppData%\Programs\Python\Python312\python.exe"
if not exist "%PYTHON%" (
    where py >nul 2>&1
    if not errorlevel 1 (
        set "PYTHON=py -3.12"
    ) else (
        echo Python 3.12 was not found.
        exit /b 1
    )
)

if not exist ".venv" (
    %PYTHON% -m venv .venv
    if errorlevel 1 exit /b 1
)

call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --clean BinanMonitoring.spec
if errorlevel 1 exit /b 1

if exist "BinanMonitoring-Windows.zip" del "BinanMonitoring-Windows.zip"
powershell -NoProfile -Command "Compress-Archive -Path 'dist\BinanMonitoring.exe','README.txt' -DestinationPath 'BinanMonitoring-Windows.zip'"

echo.
echo Build complete:
echo   EXE: %CD%\dist\BinanMonitoring.exe
echo   ZIP: %CD%\BinanMonitoring-Windows.zip
endlocal
