@echo off
setlocal enabledelayedexpansion
title Word-to-Excel Converter

cls
echo.
echo ========================================
echo    WORD-TO-EXCEL CONVERTER
echo    Plymouth Rock Assurance
echo ========================================
echo.

pushd "%~dp0"

REM Find free port starting from 9000
set "PORT=9000"
:check_port
netstat -ano | findstr ":%PORT%" | findstr "LISTENING" >nul 2>&1
if not errorlevel 1 (
    set /a PORT+=1
    if !PORT! GTR 9010 (
        echo ERROR: No available ports found
        pause
        popd
        exit /b 1
    )
    goto check_port
)

echo [OK] Found available port: %PORT%
echo.
echo [..] Starting Streamlit server...
echo.

REM Start Streamlit in background
start /B cmd /c "streamlit run streamlit_app.py --server.port %PORT% --server.headless true --browser.gatherUsageStats false 2>nul"

REM Wait for server to be ready
echo [..] Waiting for server to start...
set "RETRY=0"
:wait_loop
timeout /t 1 /nobreak >nul
netstat -ano | findstr ":%PORT%" | findstr "LISTENING" >nul 2>&1
if errorlevel 1 (
    set /a RETRY+=1
    if !RETRY! GTR 15 (
        echo.
        echo [ERROR] Server failed to start
        echo.
        pause
        popd
        exit /b 1
    )
    goto wait_loop
)

echo [OK] Server is ready!
echo.
echo [..] Opening browser...
echo.

REM Open browser
start http://localhost:%PORT%

REM Give browser time to open
timeout /t 2 /nobreak >nul

cls
echo.
echo ========================================
echo    APP IS RUNNING!
echo ========================================
echo.
echo  URL: http://localhost:%PORT%
echo.
echo  If browser didn't open automatically:
echo  1. Open any web browser
echo  2. Go to: http://localhost:%PORT%
echo.
echo ========================================
echo  KEEP THIS WINDOW OPEN
echo  Close window or press any key to stop
echo ========================================
echo.

pause >nul

echo.
echo [..] Stopping application...

REM Kill the process
for /f "tokens=5" %%a in ('netstat -ano ^| findstr ":%PORT%" ^| findstr "LISTENING"') do (
    taskkill /PID %%a /F >nul 2>&1
)

echo [OK] Stopped!

popd

timeout /t 2 /nobreak >nul