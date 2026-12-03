@echo off
setlocal
cd /d "%~dp0"

echo.
echo  AVM Shipment Monitoring Dashboard
echo  ---------------------------------
echo  Private local access: http://localhost:8080
echo  This server accepts connections from this computer only.
echo.
echo  Keep this window open while using the dashboard.
echo  Press Ctrl+C to stop the server.
echo.
py -m http.server 8080 --bind 127.0.0.1
echo.
echo  Dashboard server stopped.
pause
endlocal
