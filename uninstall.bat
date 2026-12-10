@echo off
setlocal

set "INSTALL_DIR=%LOCALAPPDATA%\move2NewFolder"
set "SENDTO_LNK=%APPDATA%\Microsoft\Windows\SendTo\Move to New Folder.lnk"

echo ==================================================
echo   Move to New Folder - Uninstaller
echo ==================================================
echo.

reg delete "HKCU\Software\Classes\AllFilesystemObjects\shell\MoveToNewFolder" /f >nul 2>&1
reg delete "HKCU\Software\Classes\*\shell\MoveToNewFolder" /f >nul 2>&1
reg delete "HKCU\Software\Classes\Directory\shell\MoveToNewFolder" /f >nul 2>&1

if exist "%SENDTO_LNK%" (
    del /f /q "%SENDTO_LNK%"
)

if exist "%INSTALL_DIR%" (
    rmdir /s /q "%INSTALL_DIR%"
)

echo [OK] Uninstalled successfully!
echo.
pause
endlocal
