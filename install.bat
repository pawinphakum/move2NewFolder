@echo off
setlocal

set "INSTALL_DIR=%LOCALAPPDATA%\move2NewFolder"
set "SCRIPT_SRC=%~dp0move2NewFolder.vbs"
set "SCRIPT_DST=%INSTALL_DIR%\move2NewFolder.vbs"
set "SENDTO_LNK=%APPDATA%\Microsoft\Windows\SendTo\Move to New Folder.lnk"

echo ==================================================
echo   Move to New Folder - Installer
echo ==================================================
echo.

if not exist "%SCRIPT_SRC%" (
    echo [ERROR] move2NewFolder.vbs not found in the same folder as install.bat.
    echo Please extract all files from the ZIP before installing.
    echo.
    pause
    exit /b 1
)

if not exist "%INSTALL_DIR%" (
    mkdir "%INSTALL_DIR%"
)

copy /y "%SCRIPT_SRC%" "%SCRIPT_DST%" >nul
if errorlevel 1 (
    echo [ERROR] Failed to copy script to "%INSTALL_DIR%".
    echo.
    pause
    exit /b 1
)

rem Clean up legacy per-type keys if present
reg delete "HKCU\Software\Classes\*\shell\MoveToNewFolder" /f >nul 2>&1
reg delete "HKCU\Software\Classes\Directory\shell\MoveToNewFolder" /f >nul 2>&1

rem Register right-click context menu for all files, folders, and mixed selections
reg add "HKCU\Software\Classes\AllFilesystemObjects\shell\MoveToNewFolder" /ve /d "Move to New Folder" /f >nul
if errorlevel 1 goto :reg_error
reg add "HKCU\Software\Classes\AllFilesystemObjects\shell\MoveToNewFolder" /v "Icon" /d "shell32.dll,3" /f >nul
if errorlevel 1 goto :reg_error
reg add "HKCU\Software\Classes\AllFilesystemObjects\shell\MoveToNewFolder\command" /ve /d "wscript.exe \"%SCRIPT_DST%\" /ctx \"%%1\"" /f >nul
if errorlevel 1 goto :reg_error

echo [OK] Context menu registered (AllFilesystemObjects).

rem Also create shortcut in SendTo folder
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut($env:SENDTO_LNK); $s.TargetPath = $env:SCRIPT_DST; $s.IconLocation = 'shell32.dll,3'; $s.Save()"
if exist "%SENDTO_LNK%" (
    echo [OK] SendTo shortcut created: %SENDTO_LNK%
) else (
    echo [WARN] Could not create SendTo shortcut.
)

echo.
echo [OK] Installed successfully!
echo.
echo Script path: %SCRIPT_DST%
echo Usage 1: Right-click file(s)/folder(s) ^> Move to New Folder
echo Usage 2: Right-click file(s)/folder(s) ^> Send to ^> Move to New Folder
echo (Windows 11: Shift + Right-click, or Right-click ^> Show more options)
echo.
pause
endlocal
exit /b 0

:reg_error
echo [ERROR] Failed to register right-click context menu in Registry.
echo.
pause
endlocal
exit /b 1
