@echo off
setlocal

echo CoreTax PDF Matcher prerequisites
echo =================================
echo.

where python >nul 2>nul
if %errorlevel% neq 0 (
    where py >nul 2>nul
)

if %errorlevel% neq 0 (
    echo Python was not found.
    echo.
    where winget >nul 2>nul
    if %errorlevel% neq 0 (
        echo winget was not found, so Python cannot be installed automatically.
        echo Please install Python 3.11 or newer from https://www.python.org/downloads/
        echo Make sure to enable "Add python.exe to PATH" during installation.
        pause
        exit /b 1
    )

    echo Installing Python with winget...
    winget install --id Python.Python.3.12 --source winget --accept-package-agreements --accept-source-agreements
    if %errorlevel% neq 0 (
        echo Python installation failed.
        pause
        exit /b 1
    )
)

where py >nul 2>nul
if %errorlevel% equ 0 (
    set "PYTHON_CMD=py"
) else (
    set "PYTHON_CMD=python"
)

echo.
echo Using Python:
%PYTHON_CMD% --version
if %errorlevel% neq 0 (
    echo Python is installed but could not be started.
    echo You may need to close and reopen this terminal, then run this file again.
    pause
    exit /b 1
)

echo.
echo Upgrading pip...
%PYTHON_CMD% -m pip install --upgrade pip
if %errorlevel% neq 0 (
    echo pip upgrade failed.
    pause
    exit /b 1
)

echo.
echo Installing required Python packages...
%PYTHON_CMD% -m pip install nicegui openpyxl
if %errorlevel% neq 0 (
    echo Dependency installation failed.
    pause
    exit /b 1
)

echo.
echo Verifying installed packages...
%PYTHON_CMD% -c "import nicegui, openpyxl; print('nicegui and openpyxl are installed successfully.')"
if %errorlevel% neq 0 (
    echo Dependency verification failed.
    pause
    exit /b 1
)

echo.
echo All prerequisites are ready.
echo You can now run:
echo     python cortax_pdf_matcher.py
echo.
pause
