@echo off
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (
    py sync_github.py
    if errorlevel 1 pause & exit /b 1
    py generate_cv.py
) else (
    python sync_github.py
    if errorlevel 1 pause & exit /b 1
    python generate_cv.py
)
echo.
echo Finished. Check the output folder.
pause
