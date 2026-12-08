@echo off
setlocal
cd /d "%~dp0"
if exist ".venv\Scripts\python.exe" (
  ".venv\Scripts\python.exe" web_app.py
) else (
  where py >nul 2>nul
  if errorlevel 1 (
    python web_app.py
  ) else (
    py -3 web_app.py
  )
)
if errorlevel 1 (
  echo.
  echo Impossible de lancer l'application. Verifiez Python et installez requirements.txt.
  pause
)
endlocal
