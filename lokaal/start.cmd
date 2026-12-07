@echo off
rem Mijn opvolging - start de lokale server (alleen deze pc). Laat dit venster open.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0serve.ps1"
if errorlevel 1 pause
pause
