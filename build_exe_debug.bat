@echo off
rem Diagnostic build: dist\ValeraDebug.exe is the same program with a console window.
rem If Valera.exe does not start, run this file and then start dist\ValeraDebug.exe
rem from a command prompt: the console shows the error text. The program also writes
rem %APPDATA%\ValeraSoft\Valera\logs\startup.log and, on a failure before the window,
rem valera_crash_<date>.txt next to the exe.
rem Usage:  build_exe_debug.bat [--no-pause]
setlocal EnableExtensions
set "VALERA_SPEC_CONSOLE=1"
set "VALERA_SPEC_NAME=ValeraDebug"
call "%~dp0build_exe.bat" --no-pause %*
if errorlevel 1 goto :fail
echo.
echo Run it from a command prompt to keep the console open:
echo     "%CD%\dist\ValeraDebug.exe"
if /i not "%~1"=="--no-pause" pause
exit /b 0

:fail
echo.
echo Build FAILED. See the messages above.
if /i not "%~1"=="--no-pause" pause
exit /b 1
