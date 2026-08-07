@echo off
cd /d "%~dp0"
echo Installing DocBinder's requirements...
where py >nul 2>nul
if %errorlevel%==0 (
    py -3 -m pip install -r requirements.txt
) else (
    where python >nul 2>nul
    if %errorlevel%==0 (
        python -m pip install -r requirements.txt
    ) else (
        echo.
        echo Python is not installed. Get it from https://www.python.org/downloads/
        echo IMPORTANT: on the first install screen, tick "Add python.exe to PATH".
        echo Then run this file again.
        pause
        exit /b 1
    )
)
echo.
echo Done. Double click start.bat to run DocBinder.
pause
