@echo off
rem Phone access launcher (Windows) - opt-in, same Wi-Fi only.
rem
rem Starts the SAME AdibaFinance server, but reachable from other
rem devices on this local network (Android / iPhone / tablet on the
rem same Wi-Fi) at http://<this-PC-number>:8000/ - the server window
rem (started minimized) prints the exact address. Edits made on the
rem phone save back to this PC's database.xlsx, like PC edits.
rem The normal AdibaFinance.bat/.vbs stay PC-only (127.0.0.1).
rem
rem WARNING: there is no real password. Anyone on this Wi-Fi can
rem open and edit the data while this runs. Use on trusted home
rem Wi-Fi only, and never port-forward your router for this.
cd /d "%~dp0"
title Finance Database System - Phone Access (same Wi-Fi)
echo.
echo === Phone access ON (same Wi-Fi) ===
echo.
echo This PC's network number(s) - on your phone open one of these:
ipconfig | findstr /C:"IPv4"
echo   e.g. http://192.168.1.10:8000/
echo (the minimized server window also prints the exact address)
echo.
echo Important: keep this PC on and on the same Wi-Fi as the phone.
echo Stop phone access any time by running stop-site.bat, or just
echo launch AdibaFinance.vbs afterwards (back to PC-only mode).
echo.
set "HOST=0.0.0.0"
call "%~dp0AdibaFinance.bat"
