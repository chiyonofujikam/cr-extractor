@echo off
REM Advanced build script with options for different build types
REM Usage: build_exe_advanced.bat [gui|cli|both]

setlocal enabledelayedexpansion

set BUILD_TYPE=%1
if "%BUILD_TYPE%"=="" set BUILD_TYPE=gui

echo ========================================
echo CR Extractor - Advanced Build Script
echo ========================================
echo Build type: %BUILD_TYPE%
echo.

REM Check if uv is available
uv --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: uv is not installed or not in PATH
    echo Please install uv: pip install uv
    pause
    exit /b 1
)

echo [1/5] Installing/Updating PyInstaller...
uv pip install --upgrade pyinstaller
if errorlevel 1 (
    echo ERROR: Failed to install PyInstaller
    pause
    exit /b 1
)

echo.
echo [2/5] Cleaning previous build artifacts...
if exist "build" rmdir /s /q "build"
if exist "dist" rmdir /s /q "dist"
if exist "*.spec" del /q "*.spec"
echo Cleanup complete.

echo.
echo [3/5] Building executable(s)...

if "%BUILD_TYPE%"=="gui" goto BUILD_GUI
if "%BUILD_TYPE%"=="cli" goto BUILD_CLI
if "%BUILD_TYPE%"=="both" goto BUILD_BOTH
goto BUILD_GUI

:BUILD_GUI
echo Building GUI executable...
uv run pyinstaller ^
    --name="CR_Extractor_GUI" ^
    --onefile ^
    --windowed ^
    --icon=NONE ^
    --add-data="README.md;." ^
    --hidden-import="pandas" ^
    --hidden-import="numpy" ^
    --hidden-import="docx" ^
    --hidden-import="xlsxwriter" ^
    --hidden-import="ttkbootstrap" ^
    --hidden-import="openpyxl" ^
    --hidden-import="tkinter" ^
    --hidden-import="PIL" ^
    --hidden-import="PIL._tkinter_finder" ^
    --collect-all="ttkbootstrap" ^
    --collect-all="pandas" ^
    --collect-all="numpy" ^
    --collect-all="docx" ^
    --collect-all="openpyxl" ^
    --exclude-module="matplotlib" ^
    --exclude-module="scipy" ^
    extractor/gui.py
goto BUILD_DONE

:BUILD_CLI
echo Building CLI executable...
uv run pyinstaller ^
    --name="CR_Extractor_CLI" ^
    --onefile ^
    --console ^
    --icon=NONE ^
    --add-data="README.md;." ^
    --hidden-import="pandas" ^
    --hidden-import="numpy" ^
    --hidden-import="docx" ^
    --hidden-import="xlsxwriter" ^
    --hidden-import="openpyxl" ^
    --collect-all="pandas" ^
    --collect-all="numpy" ^
    --collect-all="docx" ^
    --collect-all="openpyxl" ^
    extractor/cli.py
goto BUILD_DONE

:BUILD_BOTH
echo Building both GUI and CLI executables...
call :BUILD_GUI
call :BUILD_CLI
goto BUILD_DONE

:BUILD_DONE
if errorlevel 1 (
    echo.
    echo ERROR: Build failed!
    pause
    exit /b 1
)

echo.
echo [4/5] Build completed successfully!
echo.

echo [5/5] Verifying executables...
if "%BUILD_TYPE%"=="gui" (
    if exist "dist\CR_Extractor_GUI.exe" (
        echo SUCCESS: GUI executable created!
        dir "dist\CR_Extractor_GUI.exe" | find "CR_Extractor_GUI.exe"
    )
)
if "%BUILD_TYPE%"=="cli" (
    if exist "dist\CR_Extractor_CLI.exe" (
        echo SUCCESS: CLI executable created!
        dir "dist\CR_Extractor_CLI.exe" | find "CR_Extractor_CLI.exe"
    )
)
if "%BUILD_TYPE%"=="both" (
    if exist "dist\CR_Extractor_GUI.exe" (
        echo SUCCESS: GUI executable created!
        dir "dist\CR_Extractor_GUI.exe" | find "CR_Extractor_GUI.exe"
    )
    if exist "dist\CR_Extractor_CLI.exe" (
        echo SUCCESS: CLI executable created!
        dir "dist\CR_Extractor_CLI.exe" | find "CR_Extractor_CLI.exe"
    )
)

echo.
echo ========================================
echo Build Summary
echo ========================================
echo Executables are located in the 'dist' folder.
echo You can now distribute these standalone files.
echo.
echo Note: These executables include all dependencies
echo and do not require Python to be installed.
echo.
pause

