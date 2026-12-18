@echo off
rem Build Valera.exe (a single file with the icon) into dist\Valera.exe.
rem Needs 64-bit Python 3.11-3.15 with tkinter (https://www.python.org/downloads/windows/).
rem Usage:  build_exe.bat [--no-pause]
setlocal EnableExtensions
cd /d "%~dp0"

rem Prefer a Python version the build was verified with; fall back to whatever is installed.
rem 3.11 and 3.12 come first: the exe built with them also runs on old Windows 10 builds (1607).
rem A Python without tkinter is skipped: the interface needs it.
set "PY="
for %%V in (3.12 3.11 3.13 3.14 3.15) do (
    if not defined PY (
        py -%%V-64 -c "import tkinter" >nul 2>&1 && set "PY=py -%%V-64"
    )
)
if not defined PY where python >nul 2>&1 && set "PY=python"
if not defined PY (
    echo [ERROR] Python not found. Install 64-bit Python 3.11-3.15 and select "Add python.exe to PATH".
    goto :fail
)

%PY% -c "import struct,sys; v=sys.version_info; sys.exit(0 if struct.calcsize('P')==8 and (3,11)<=v[:2]<(3,16) else 1)"
if errorlevel 1 (
    echo [ERROR] 64-bit Python 3.11-3.15 is required, found:
    %PY% -c "import struct,sys; print('       ' + sys.version.split()[0], '64-bit' if struct.calcsize('P')==8 else '32-bit')"
    goto :fail
)
%PY% -c "import tkinter" >nul 2>&1
if errorlevel 1 (
    echo [ERROR] This Python has no tkinter (tcl/tk). Reinstall Python and keep "tcl/tk and IDLE" checked.
    goto :fail
)

if exist ".venv\Scripts\python.exe" (
    echo [1/3] Using the existing virtual environment .venv
) else (
    echo [1/3] Creating virtual environment .venv
    %PY% -m venv .venv || goto :fail
)

echo [2/3] Installing libraries
".venv\Scripts\python.exe" -m pip install --disable-pip-version-check -r requirements.txt || goto :fail

echo [3/3] Building dist\Valera.exe
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean Valera.spec || goto :fail

echo.
echo Done: %CD%\dist\Valera.exe
if /i not "%~1"=="--no-pause" pause
exit /b 0

:fail
echo.
echo Build FAILED. See the messages above.
if /i not "%~1"=="--no-pause" pause
exit /b 1
