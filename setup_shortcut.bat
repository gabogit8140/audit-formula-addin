@echo off
echo ==========================================
echo Setting up Audit Formula Add-in Shortcut
echo ==========================================
echo 1. Verifying SSL developer certificates...
npx office-addin-dev-certs verify >nul 2>&1
if %errorlevel% neq 0 (
    echo Developer certificates are not trusted. Installing now...
    npx office-addin-dev-certs install
    if %errorlevel% neq 0 (
        echo Failed to install developer certificates.
        pause
        exit /b %errorlevel%
    )
) else (
    echo Developer certificates are already trusted.
)

echo.
echo 2. Generating .ico file from PNG icon...
python "%~dp0scripts\generate_icon.py"
if %errorlevel% neq 0 (
    echo Failed to generate icon.
    pause
    exit /b %errorlevel%
)

echo.
echo 3. Creating Windows shortcut...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\create_shortcut.ps1"
if %errorlevel% neq 0 (
    echo Failed to create shortcut.
    pause
    exit /b %errorlevel%
)

echo.
echo Shortcut setup complete! You can search for 'Audit Formula Add-in' in your Start Menu and Pin to Start.
pause
