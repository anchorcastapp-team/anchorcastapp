@echo off
setlocal
cd /d "%~dp0"
echo.
echo   AnchorCast - AI Church Presentation
echo   ---------------------------------
echo.

where node >nul 2>&1
if %errorlevel% neq 0 (
  echo   Node.js not found.
  echo   Please install Node.js 24 from https://nodejs.org
  echo   Then run this file again.
  pause
  exit /b 1
)

echo   Node.js detected: 
node -v
node -e "process.exit(Number(process.versions.node.split('.')[0]) >= 24 ? 0 : 1)"
if errorlevel 1 (
  echo   Use Node.js 24 or later for this source checkout.
  pause
  exit /b 1
)

echo.

if not exist node_modules (
  echo   Installing dependencies ^(first run only^)...
  call npm ci
  if errorlevel 1 exit /b 1
  echo   Done.
)

echo.
echo   Launching AnchorCast...
echo.
call npm start
exit /b %errorlevel%
