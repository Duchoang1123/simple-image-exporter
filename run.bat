@echo off
setlocal
cd /d "%~dp0"
where python >nul 2>&1
if errorlevel 1 (
    where py >nul 2>&1
    if errorlevel 1 (
        echo Python not found. Please install Python or contact IT.
        pause
        exit /b 1
    )
    set "PY=py -3"
) else (
    set "PY=python"
)
%PY% -c "import tkinter, PIL, openpyxl"
if errorlevel 1 (
    echo Required libraries are missing. Install with an approved Python environment:
    echo %PY% -m pip install Pillow openpyxl
    pause
    exit /b 1
)
%PY% "%~dp0app.py"
if errorlevel 1 pause
endlocal
