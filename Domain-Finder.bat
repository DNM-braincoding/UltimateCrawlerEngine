@echo off
cd /d "%~dp0"
D:

if "%~1"=="" (
    cmd /k "python domain_finder_gui.py"
) else (
    cmd /k "python domain_finder_gui.py %*"
)

pause
