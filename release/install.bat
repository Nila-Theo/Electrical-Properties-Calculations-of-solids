@echo off
setlocal

set "APP_NAME=ElectricalProperties"
set "SOURCE_EXE=%~dp0dist\ElectricalProperties.exe"
set "INSTALL_DIR=%LOCALAPPDATA%\Programs\%APP_NAME%"
set "INSTALLED_EXE=%INSTALL_DIR%\%APP_NAME%.exe"

if not exist "%SOURCE_EXE%" (
    echo Error: Could not find "%SOURCE_EXE%".
    echo Make sure this installer is run from the project folder with dist\ElectricalProperties.exe present.
    pause
    exit /b 1
)

if not exist "%INSTALL_DIR%" (
    mkdir "%INSTALL_DIR%"
    if errorlevel 1 (
        echo Error: Could not create the installation folder "%INSTALL_DIR%".
        pause
        exit /b 1
    )
)

copy /Y "%SOURCE_EXE%" "%INSTALLED_EXE%" >nul
if errorlevel 1 (
    echo Error: Could not copy the application to "%INSTALLED_EXE%".
    pause
    exit /b 1
)

choice /C YN /M "Create a Start Menu shortcut"
if errorlevel 2 goto shortcut_skipped

powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference = 'Stop'; $shell = New-Object -ComObject WScript.Shell; $shortcut = $shell.CreateShortcut((Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Electrical Properties.lnk')); $shortcut.TargetPath = (Join-Path $env:LOCALAPPDATA 'Programs\ElectricalProperties\ElectricalProperties.exe'); $shortcut.WorkingDirectory = (Join-Path $env:LOCALAPPDATA 'Programs\ElectricalProperties'); $shortcut.Save()"
if errorlevel 1 (
    echo Error: The application was copied, but the Start Menu shortcut could not be created.
    pause
    exit /b 1
)
echo Start Menu shortcut created.
goto installation_complete

:shortcut_skipped
echo Start Menu shortcut skipped.

:installation_complete
echo Installation complete.
echo Application: "%INSTALLED_EXE%"
pause
exit /b 0
