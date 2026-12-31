@echo off
setlocal
cd /d "%~dp0"

if not exist "node_modules" (
  echo Installing dependencies...
  call npm install
)

if not defined PORT set PORT=3000
set "URL=http://localhost:%PORT%"
set "AUTO_SHUTDOWN=1"

echo Starting HubSpot Client Commands Center (auto-stops when you close the browser tab)...

if exist ".env" (
  start "HubSpot Command Center" /min cmd /c "node --env-file=.env server.js"
) else (
  start "HubSpot Command Center" /min cmd /c "node server.js"
)

timeout /t 2 /nobreak >nul
start "" "%URL%"
endlocal
