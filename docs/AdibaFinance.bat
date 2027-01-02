@echo off
rem Finance Database System - 1-click launcher (Windows)
rem
rem NO administrator password is needed, in this order:
rem   1. Portable Python downloaded by an earlier run (.python-embed) -> use it.
rem   2. Python already installed on this PC -> use it.
rem   3. Neither: download the official embeddable Python zip from python.org
rem      and unpack it into .python-embed in THIS folder only - no installer,
rem      no winget, no PATH change, no admin prompt. One time only (~12 MB);
rem      later runs reuse the folder and work offline.
rem   4. Only if that download fails: the official per-user installer
rem      (InstallAllUsers=0) as a last resort. This one may still show a
rem      UAC prompt on some PCs, which is why it is no longer first.
cd /d "%~dp0"
title Finance Database System
set "EMBED_DIR=%~dp0.python-embed"
set "EMBED_PY=%EMBED_DIR%\python.exe"
set "EMBED_ZIP=%TEMP%\adibafinance-python-embed.zip"

rem --- restart fresh: stop any older server still on port 8000 so the
rem --- latest code runs (a stale hidden server keeps serving old data)
for /f "tokens=5" %%a in ('netstat -ano ^| findstr :8000 ^| findstr LISTENING') do taskkill /PID %%a /F >nul 2>&1
timeout /t 1 /nobreak >nul

rem --- 1. portable copy from a previous run ---
if exist "%EMBED_PY%" goto run_portable

rem --- 2. Python already installed on this PC ---
py -3 --version >nul 2>&1
if not errorlevel 1 goto run_pyw
python --version >nul 2>&1
if not errorlevel 1 goto run_pythoncmd

rem --- 3. download portable Python (no admin rights needed) ---
echo Python 3 not found on this PC.
echo Downloading portable Python into this folder ^(no admin rights needed, one time only^)...
echo.
if exist "%EMBED_ZIP%" del /f /q "%EMBED_ZIP%" >nul 2>&1
curl -L --fail -o "%EMBED_ZIP%" "https://www.python.org/ftp/python/3.12.7/python-3.12.7-embed-amd64.zip"
if not errorlevel 1 goto extract_embed
echo curl unavailable or download failed - retrying with PowerShell...
powershell -NoProfile -Command "Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/3.12.7/python-3.12.7-embed-amd64.zip' -OutFile '%EMBED_ZIP%'"
if exist "%EMBED_ZIP%" goto extract_embed
goto fallback_installer

:extract_embed
echo Unpacking portable Python...
if not exist "%EMBED_DIR%" mkdir "%EMBED_DIR%"
tar -xf "%EMBED_ZIP%" -C "%EMBED_DIR%" >nul 2>&1
if exist "%EMBED_PY%" goto run_portable
powershell -NoProfile -Command "Expand-Archive -LiteralPath '%EMBED_ZIP%' -DestinationPath '%EMBED_DIR%' -Force"
if exist "%EMBED_PY%" goto run_portable
echo Portable unpack failed - trying the per-user installer instead.
goto fallback_installer

rem --- 4. last resort: official per-user installer ---
:fallback_installer
echo Downloading Python 3 installer from python.org (per-user)...
powershell -NoProfile -Command "Invoke-WebRequest -Uri 'https://www.python.org/ftp/python/3.12.7/python-3.12.7-amd64.exe' -OutFile '%TEMP%\python-3.12.7-amd64.exe'"
if exist "%TEMP%\python-3.12.7-amd64.exe" "%TEMP%\python-3.12.7-amd64.exe" /quiet InstallAllUsers=0 PrependPath=1 Include_test=0 Include_launcher=1
py -3 --version >nul 2>&1
if not errorlevel 1 goto run_pyw
python --version >nul 2>&1
if not errorlevel 1 goto run_pythoncmd
goto failed

:run_portable
if exist "%EMBED_DIR%\pythonw.exe" goto run_portablew
start "" /min "%EMBED_PY%" server.py
goto open
:run_portablew
start "" /min "%EMBED_DIR%\pythonw.exe" server.py
goto open

:run_pyw
pyw -3 --version >nul 2>&1
if errorlevel 1 goto run_py_visible
start "" /min pyw -3 server.py
goto open
:run_py_visible
start "" /min py -3 server.py
goto open

:run_pythoncmd
pythonw --version >nul 2>&1
if errorlevel 1 goto run_python_visible
start "" /min pythonw server.py
goto open
:run_python_visible
start "" /min python server.py
goto open

:open
timeout /t 2 /nobreak >nul
start http://localhost:8000/
exit

:failed
echo.
echo Could not get Python running automatically ^(no internet, or python.org blocked?^).
echo Nothing was installed and no administrator rights were used.
echo You can still open the page directly in your browser - browser-only
echo CSV/Excel import, edit and Export CSV work there; only the linked
echo Excel auto-sync needs this server:
echo   %~dp0index.html
start "" "%~dp0index.html"
pause
