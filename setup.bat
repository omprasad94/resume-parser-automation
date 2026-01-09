@echo off
echo ========================================
echo Resume Parser Setup
echo ========================================
echo.

echo Checking Python installation...
python --version
if errorlevel 1 (
    echo ERROR: Python is not installed or not in PATH
    echo Please install Python from https://www.python.org/downloads/
    pause
    exit /b 1
)

echo.
echo Creating virtual environment...
python -m venv venv

echo.
echo Activating virtual environment...
call venv\Scripts\activate.bat

echo.
echo Installing required packages...
pip install --upgrade pip
pip install watchdog openpyxl pdfplumber python-docx spacy pandas

echo.
echo Downloading language model...
python -m spacy download en_core_web_sm

echo.
echo ========================================
echo Setup Complete!
echo ========================================
echo.
echo Next step: Double-click 'start_resume_parser.bat' to run the automation
echo.
pause