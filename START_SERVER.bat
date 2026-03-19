@echo off
echo.
echo  ================================================
echo   LabOS - Lab Inventory Management System
echo   Starting server...
echo  ================================================
echo.

:: Check if Node.js is installed
where node >nul 2>&1
if %errorlevel% neq 0 (
  echo  ERROR: Node.js is not installed!
  echo.
  echo  Please install Node.js from: https://nodejs.org
  echo  Download the LTS version and run the installer.
  echo  Then double-click this file again.
  echo.
  pause
  exit /b 1
)

:: Install dependencies if needed
if not exist "node_modules" (
  echo  Installing dependencies for the first time...
  echo  This only happens once. Please wait...
  echo.
  call npm install
  echo.
)

:: Repair incomplete installs or missing native modules
node -e "require('better-sqlite3')" >nul 2>&1
if %errorlevel% neq 0 (
  echo  Repairing better-sqlite3 for this Node.js version...
  echo.
  call npm rebuild better-sqlite3
  echo.
  node -e "require('better-sqlite3')" >nul 2>&1
  if %errorlevel% neq 0 (
    echo  Rebuild did not fix it. Reinstalling dependencies...
    echo.
    call npm install
    echo.
    node -e "require('better-sqlite3')" >nul 2>&1
  )
  if %errorlevel% neq 0 (
    echo  ERROR: better-sqlite3 could not be prepared for the current Node.js version.
    echo.
    echo  Try running these commands manually in this folder:
    echo    npm rebuild better-sqlite3
    echo    npm install
    echo.
    pause
    exit /b 1
  )
)

:: Create data directory if needed
if not exist "data" mkdir data

echo  Starting LabOS server...
echo  Keep this window open while using the system.
echo.
node server.js

pause
