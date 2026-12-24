@echo off
REM One-click build of PdfTableToExcel.exe on Windows.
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

echo Building PdfTableToExcel.exe ...
py -m PyInstaller --clean --noconfirm pdf_table_to_excel.spec
if errorlevel 1 (
    echo Build failed. See the messages above.
    pause
    exit /b 1
)

echo.
echo Done: dist\PdfTableToExcel.exe
echo Double-click it to run with the bundled sample data,
echo or put your own PDF in a sample_data folder next to the .exe.
pause
