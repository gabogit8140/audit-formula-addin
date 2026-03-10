@echo off
echo Clearing Office Add-in Cache...
if exist "%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\" (
    rmdir /s /q "%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\"
    echo Cache cleared successfully.
) else (
    echo Cache directory not found.
)

cd /d "C:\Users\Francois.Gaborel\Downloads\Audit Formula Excel Add-in"
npm run start
pause
