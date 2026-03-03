@echo off
setlocal

python -m PyInstaller --noconfirm --clean bill_extraction_app.spec
if errorlevel 1 (
    echo.
    echo Build failed.
    exit /b %errorlevel%
)

echo.
echo Build complete.
echo Run: dist\bill_extraction_app\bill_extraction_app.exe
