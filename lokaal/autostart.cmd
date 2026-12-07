@echo off
rem Zet de server aan, laat hem op de achtergrond draaien en bij elke keer inloggen starten. Opnieuw uitvoeren na een update.
if not exist "%~dp0serve.ps1" (
  echo serve.ps1 niet gevonden. Pak eerst de hele zip uit.
  pause
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0serve.ps1" -Autostart
echo.
pause
