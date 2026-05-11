@echo off
echo ================================================
echo  Headway - Build Installer
echo ================================================
echo.

:: Step 1 - Rebuild the PyInstaller executable
echo [1/2] Rebuilding executable with PyInstaller...
pyinstaller --noconfirm Headway.spec
if errorlevel 1 (
    echo ERROR: PyInstaller build failed.
    pause
    exit /b 1
)
echo Done.
echo.

:: Step 2 - Build the Inno Setup installer
echo [2/2] Building installer with Inno Setup...
set ISCC="C:\Users\jeaton\AppData\Local\Programs\Inno Setup 6\ISCC.exe"
if not exist %ISCC% (
    echo ERROR: Inno Setup 6 not found at %ISCC%
    echo Please install it from: https://jrsoftware.org/isdl.php
    pause
    exit /b 1
)

if not exist installer_output mkdir installer_output
%ISCC% Headway.iss
if errorlevel 1 (
    echo ERROR: Inno Setup build failed.
    pause
    exit /b 1
)

echo.
echo ================================================
echo  SUCCESS! Installer is ready:
echo  installer_output\Headway_Setup.exe
echo ================================================
pause
