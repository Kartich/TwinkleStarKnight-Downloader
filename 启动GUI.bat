@echo off
setlocal
cd /d "%~dp0"
set "LAUNCHER=%~dp0ui\launch_gui.pyw"

rem Start the windowed launcher detached: `start ""` lets this console exit at
rem once, so no black cmd window stays behind the GUI.
where pythonw.exe >nul 2>nul
if not errorlevel 1 (
    start "" pythonw.exe "%LAUNCHER%"
    exit /b 0
)

if exist "%LOCALAPPDATA%\Programs\Python\Python310\pythonw.exe" (
    start "" "%LOCALAPPDATA%\Programs\Python\Python310\pythonw.exe" "%LAUNCHER%"
    exit /b 0
)

rem No windowed interpreter found: fall back to console Python so errors stay visible.
where python.exe >nul 2>nul
if not errorlevel 1 (
    python "%LAUNCHER%"
    exit /b 0
)

echo [ERROR] Python 3 was not found.
echo Install Python 3.10 or newer from https://www.python.org/downloads/windows/
pause