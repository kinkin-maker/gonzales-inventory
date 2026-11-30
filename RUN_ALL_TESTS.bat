@echo off
cd /d "%~dp0"
echo ========================================
echo RUN_ALL_TESTS - Gonzales Inventory
echo ========================================
echo.

echo [1/4] Running unit tests (tests.js)...
node tests.js
if errorlevel 1 (
  echo.
  echo UNIT TESTS FAILED
  pause
  exit /b 1
)

echo.
echo [2/4] Running walkthrough test (test-walkthrough.js)...
node test-walkthrough.js
if errorlevel 1 (
  echo.
  echo WALKTHROUGH TEST FAILED
  pause
  exit /b 1
)

echo.
echo [3/4] Running online mode test (test-online.js)...
node test-online.js
if errorlevel 1 (
  echo.
  echo ONLINE MODE TEST FAILED
  pause
  exit /b 1
)

echo.
echo [4/4] Verifying Excel file (verify_excel.js)...
node verify_excel.js
if errorlevel 1 (
  echo.
  echo EXCEL VERIFICATION FAILED
  pause
  exit /b 1
)

echo.
echo ========================================
echo ALL TESTS PASSED!
echo ========================================
pause