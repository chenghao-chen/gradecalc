@echo off
REM Builds dist\GradeCalculator.exe. Double-click this file, or run it from a terminal in this folder.
cd /d "%~dp0"
where python >nul 2>nul || (echo Python was not found. Install Python 3.10+ from python.org and try again. & pause & exit /b 1)

if not exist .build-venv (
    echo Creating a build environment...
    python -m venv .build-venv || (pause & exit /b 1)
)
call .build-venv\Scripts\activate.bat
echo Installing packages (first run takes a few minutes)...
python -m pip install --upgrade pip >nul
python -m pip install -r requirements.txt pyinstaller || (pause & exit /b 1)

echo Running the tests...
python -m pip install pytest >nul
python -m pytest -q tests || (echo Tests failed; not building. & pause & exit /b 1)

echo Building the .exe...
pyinstaller --noconfirm --clean gradecalc.spec || (pause & exit /b 1)
echo.
echo Done: %cd%\dist\GradeCalculator.exe
pause
