@echo off
REM One-click build of WebPriceMonitor.exe on Windows.
REM Requires Python 3.10+ from https://www.python.org (tick "Add python.exe to PATH").
setlocal
cd /d %~dp0

where py >nul 2>nul
if errorlevel 1 (
    echo Python launcher ^(py^) not found. Install Python from https://www.python.org and try again.
    pause
    exit /b 1
)

echo Installing dependencies...
py -m pip install --upgrade pip
py -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo Dependency installation failed.
    pause
    exit /b 1
)

echo Building WebPriceMonitor.exe ...
py -m PyInstaller --clean --noconfirm price_monitor.spec
if errorlevel 1 (
    echo Build failed. See the messages above.
    pause
    exit /b 1
)

echo.
echo Done: dist\WebPriceMonitor.exe
echo Double-click it to run with the bundled sample data,
echo or put your own files in a sample_data folder next to the .exe.
pause
