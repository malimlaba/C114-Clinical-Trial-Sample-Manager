@echo off
title BMO System

echo.
echo  BMO System - Biorepository Management ^& Organization
echo  -------------------------------------------------------
echo.

:: Check Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo  ERROR: Python is not installed or not on your PATH.
    echo.
    echo  Download Python from: https://www.python.org/downloads/
    echo  Make sure to tick "Add Python to PATH" during install.
    echo.
    pause
    exit /b 1
)

:: Check the data file exists
if not exist "data\C114_Samples.xlsx" (
    echo  ERROR: data\C114_Samples.xlsx not found.
    echo.
    echo  Make sure your Excel file is inside the 'data' folder
    echo  and is named exactly:  C114_Samples.xlsx
    echo.
    pause
    exit /b 1
)

:: Launch server
echo  Starting server...
echo  Your browser will open automatically.
echo  Close this window to stop the server.
echo.

python server.py

pause
