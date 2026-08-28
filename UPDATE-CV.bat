@echo off
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (
    py generate_cv.py
) else (
    python generate_cv.py
)
echo.
echo Finished. Check the output folder.
pause
