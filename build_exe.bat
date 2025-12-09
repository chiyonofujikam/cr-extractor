@echo off
REM Build standalone executable for CR Extractor GUI application
REM This script uses PyInstaller via uv to create a single-file executable

echo ========================================
echo CR Extractor - Build Executable
echo ========================================
echo.

REM Check if uv is available
uv --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: uv is not installed or not in PATH
    echo Please install uv: pip install uv
    pause
    exit /b 1
)

echo [1/4] Checking PyInstaller installation...
uv pip show pyinstaller >nul 2>&1
if errorlevel 1 (
    echo PyInstaller not found. Installing...
    uv pip install pyinstaller
    if errorlevel 1 (
        echo ERROR: Failed to install PyInstaller
        pause
        exit /b 1
    )
) else (
    echo PyInstaller is already installed.
)

echo.
echo [2/4] Cleaning previous build artifacts...
if exist "build" rmdir /s /q "build"
if exist "dist" rmdir /s /q "dist"
if exist "*.spec" del /q "*.spec"
echo Cleanup complete.

echo.
echo [3/4] Building executable...
echo This may take a few minutes...

uv run pyinstaller ^
    --name="CR_Extractor" ^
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
    --exclude-module="IPython" ^
    --exclude-module="jupyter" ^
    extractor/gui.py

if errorlevel 1 (
    echo.
    echo ERROR: Build failed!
    pause
    exit /b 1
)

echo.
echo [4/4] Build completed successfully!
echo.
echo Executable location: dist\CR_Extractor.exe
echo.
echo You can now distribute the CR_Extractor.exe file.
echo Note: The executable is standalone and includes all dependencies.
echo.

REM Check if executable was created
if exist "dist\CR_Extractor.exe" (
    echo SUCCESS: Executable created successfully!
    echo File size:
    dir "dist\CR_Extractor.exe" | find "CR_Extractor.exe"
) else (
    echo WARNING: Executable file not found in dist folder.
)

echo.
pause

