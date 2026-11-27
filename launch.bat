@echo off
setlocal EnableExtensions

rem ============================================================
rem  "Start" launcher for file_to_md.py  (MinerU document to Markdown)
rem  Keep this file in the same folder as file_to_md.py
rem  Double-click to start, or drag files/folders onto this file
rem ============================================================

rem Default extra arguments handed to the converter.
rem   --native-fallback   : extract Excel/Word with pure Python when LibreOffice is absent
rem   --if-exists rename  : keep previous results instead of skipping
set "FM_DEFAULT_ARGS=--native-fallback"

set "SCRIPT_DIR=%~dp0"
set "CONVERTER=%SCRIPT_DIR%file_to_md.py"
set "LAUNCHER=%SCRIPT_DIR%launcher_ui.py"
set "PY_EXE="
set "RC=0"

if not exist "%CONVERTER%" goto :missing
if not exist "%LAUNCHER%" goto :missing

cd /d "%SCRIPT_DIR%"

call :detect_python
if not defined PY_EXE goto :nopython

"%PY_EXE%" "%LAUNCHER%" %*
set "RC=%ERRORLEVEL%"
endlocal & exit /b %RC%

:missing
echo.
echo [ERROR] file_to_md.py or launcher_ui.py is missing in:
echo         %SCRIPT_DIR%
echo.
echo Press any key to close ...
pause >nul
endlocal & exit /b 1

:nopython
echo.
echo [ERROR] Python 3.10+ was not found.
echo         Install Python and tick "Add python.exe to PATH",
echo         or create a .venv folder in this directory.
echo.
echo Press any key to close ...
pause >nul
endlocal & exit /b 1

rem ---------------- pick a Python interpreter ----------------
:detect_python
set "PY_EXE="
call :try_py "%SCRIPT_DIR%.venv\Scripts\python.exe"
if defined PY_EXE goto :eof
call :try_py "%SCRIPT_DIR%.venv\python.exe"
if defined PY_EXE goto :eof
call :try_py "D:\.workbuddy\binaries\python\envs\default\Scripts\python.exe"
if defined PY_EXE goto :eof
call :try_py "python"
if defined PY_EXE goto :eof
call :try_py "py"
goto :eof

:try_py
if defined PY_EXE goto :eof
if "%~1"=="" goto :eof
if not exist "%~1" if not "%~1"=="python" if not "%~1"=="py" goto :eof
"%~1" -c "import sys" >nul 2>&1
if errorlevel 1 goto :eof
"%~1" -c "import sys; sys.exit(0 if sys.version_info>=(3,10) else 1)" >nul 2>&1
if errorlevel 1 goto :eof
set "PY_EXE=%~1"
for %%I in ("%~1") do (
    if not "%%~dpI"=="" (
        if exist "%%~dpImineru-kit.exe" set "PATH=%%~dpI;%PATH%"
        if exist "%%~dpIminer.exe" set "PATH=%%~dpI;%PATH%"
    )
)
goto :eof
