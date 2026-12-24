@echo off
setlocal EnableExtensions
cd /d "%~dp0"

echo Starting OpenURL Desktop App...
python ".\OpenURLLauncherApp.py"
set "ERR=%ERRORLEVEL%"

if not "%ERR%"=="0" (
  echo.
  echo Desktop app failed with code %ERR%.
  echo Press any key to close.
  pause >nul
)

endlocal
