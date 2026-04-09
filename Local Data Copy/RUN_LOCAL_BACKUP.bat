@echo off
setlocal enabledelayedexpansion

:: Check for admin rights
net session >nul 2>&1
if %errorLevel% neq 0 (
    echo This script requires Administrator privileges.
    echo Please right-click this file and select "Run as administrator"
    echo.
    pause
    exit /b 1
)

:: Get USB drive letter (where this batch file is located)
set "USB_DRIVE=%~d0"
set "COMPUTER_NAME=%COMPUTERNAME%"

:: Create timestamp
for /f "tokens=2 delims==" %%I in ('wmic os get localdatetime /value') do set datetime=%%I
set "TIMESTAMP=%datetime:~0,4%-%datetime:~4,2%-%datetime:~6,2%_%datetime:~8,2%%datetime:~10,2%"

set "BACKUP_NAME=%COMPUTER_NAME%_AllUsers_%TIMESTAMP%"
set "TEMP_BACKUP=%USB_DRIVE%\TEMP_%BACKUP_NAME%"

echo ========================================
echo USB Backup Script - ALL USERS
echo ========================================
echo.
echo Computer: %COMPUTER_NAME%
echo USB Drive: %USB_DRIVE%
echo.
echo This will backup Desktop, Documents, Downloads, and Pictures
echo for ALL users on this PC.
echo.
echo NOTE: .exe files will be SKIPPED