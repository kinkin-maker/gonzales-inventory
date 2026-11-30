@echo off
cd /d "%~dp0"
echo Starting Gonzales Inventory Monitoring System...
echo.
echo Installing dependencies...
npm install
echo.
echo Starting server...
node server.js
pause