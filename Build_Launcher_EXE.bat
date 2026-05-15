@echo off
title IOCL Launcher — Build EXE
color 0A

echo.
echo ================================================
echo   IOCL Launcher — Build to Standalone .EXE
echo ================================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found.
    pause & exit /b 1
)

echo Installing PyInstaller...
pip install pyinstaller --quiet

echo.
echo Building IOCL_Launcher.exe...
echo (This takes 2-4 minutes — please wait)
echo.

pyinstaller ^
    --onefile ^
    --windowed ^
    --name "IOCL_Launcher" ^
    --collect-all customtkinter ^
    --hidden-import customtkinter ^
    IOCL_Launcher.py

if errorlevel 1 (
    echo.
    echo [ERROR] Build failed. See errors above.
    pause & exit /b 1
)

echo.
echo ================================================
echo   DONE!  EXE is in:  dist\IOCL_Launcher.exe
echo ================================================
echo.
echo To share with colleagues:
echo   Copy IOCL_Launcher.exe + all .py files to one folder
echo   They double-click .exe, click Change Tool Folder
echo   All tools auto-detect — no Python needed on their PC
echo.
if exist dist\IOCL_Launcher.exe (
    explorer dist\
)
pause
