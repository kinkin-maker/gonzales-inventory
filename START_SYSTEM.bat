@echo off
cd /d "%~dp0"
echo ========================================
echo START_SYSTEM - Gonzales Inventory
echo ========================================
echo.

echo Checking for existing server on port 8000...
npx kill-port 8000 2>nul

echo Starting server...
start "Gonzales Inventory Server" cmd /k "node server.js"

echo.
echo Waiting for server to start...
timeout /t 3 /nobreak >nul

echo Opening browser...
start http://localhost:8000/welcome.html

echo.
echo Server running at http://localhost:8000
echo Excel database: data\GonzalesInventory.xlsx
echo.
echo To run tests: RUN_ALL_TESTS.bat
echo To verify Excel: node verify_excel.js
echo.
pause