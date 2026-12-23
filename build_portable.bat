@echo off
setlocal EnableExtensions
cd /d "%~dp0"

echo ======================================================================
echo   XML2Excel - Build portable Windows package (onedir)
echo ======================================================================

rem --- Find a suitable Python 3.10+ interpreter -------------------------
set "PY_CMD="
where py >nul 2>nul
if not errorlevel 1 (
    py -3 -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul
    if not errorlevel 1 set "PY_CMD=py -3"
)
if not defined PY_CMD (
    where python >nul 2>nul
    if not errorlevel 1 (
        python -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>nul
        if not errorlevel 1 set "PY_CMD=python"
    )
)
if not defined PY_CMD (
    echo [ERROR] Python 3.10 or newer was not found in PATH.
    echo         Install Python 3.12 x64 from https://www.python.org/downloads/windows/
    echo         and enable the "Add python.exe to PATH" option during setup.
    exit /b 1
)

rem --- Create / reuse an isolated build virtual environment -------------
set "VENV_DIR=%CD%\.venv-build"
set "VENV_PY=%VENV_DIR%\Scripts\python.exe"
if not exist "%VENV_PY%" (
    echo [1/5] Creating build virtual environment in .venv-build ...
    %PY_CMD% -m venv "%VENV_DIR%"
    if errorlevel 1 (
        echo [ERROR] Could not create the virtual environment.
        exit /b 1
    )
) else (
    echo [1/5] Reusing build virtual environment in .venv-build ...
)

echo [2/5] Installing build dependencies ...
"%VENV_PY%" -m pip install --disable-pip-version-check --upgrade pip
if errorlevel 1 exit /b 1
"%VENV_PY%" -m pip install --disable-pip-version-check -r requirements-build.txt
if errorlevel 1 exit /b 1

echo [3/5] Running PyInstaller ...
"%VENV_PY%" -m PyInstaller --noconfirm --clean XML2Excel.spec
if errorlevel 1 (
    echo [ERROR] PyInstaller build failed.
    exit /b 1
)

echo [4/5] Copying template.xlsx and README.txt, creating zip ...
"%VENV_PY%" tools\assemble_portable.py
if errorlevel 1 (
    echo [ERROR] Could not assemble the portable folder.
    exit /b 1
)

echo [5/5] Verifying build output ...
if not exist "dist\XML2Excel_Portable\XML2Excel.exe" (
    echo [ERROR] Missing dist\XML2Excel_Portable\XML2Excel.exe
    exit /b 1
)
if not exist "dist\XML2Excel_Portable\template.xlsx" (
    echo [ERROR] Missing dist\XML2Excel_Portable\template.xlsx
    exit /b 1
)
if not exist "dist\XML2Excel_Portable\README.txt" (
    echo [ERROR] Missing dist\XML2Excel_Portable\README.txt
    exit /b 1
)

echo.
echo ======================================================================
echo   BUILD SUCCEEDED
echo   Folder : %CD%\dist\XML2Excel_Portable
echo   Run    : dist\XML2Excel_Portable\XML2Excel.exe
echo   Zip    : dist\XML2Excel_Portable.zip
echo ======================================================================
exit /b 0
