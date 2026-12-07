@echo off
rem Mijn opvolging - start de lokale server (alleen deze pc). Laat dit venster open.
cd /d "%~dp0"
if not exist "%~dp0serve.ps1" (
  echo.
  echo serve.ps1 staat niet naast dit bestand.
  echo Je hebt start.cmd waarschijnlijk vanuit de zip geopend.
  echo Klik met rechts op de zip, kies "Alles uitpakken", en open start.cmd in de nieuwe map.
  echo.
  pause
  exit /b 1
)
if not exist "%~dp0app.html" (
  echo.
  echo app.html staat niet naast dit bestand. Pak de zip helemaal uit naar een vaste map.
  echo.
  pause
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0serve.ps1"
pause
