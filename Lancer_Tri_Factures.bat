@echo off
REM Double-clic sur ce fichier : ouvre l'interface de tri des factures.
REM pythonw.exe lance l'application sans fenetre noire.

cd /d "%~dp0"

if not exist ".venv\Scripts\pythonw.exe" goto installation_incomplete
if not exist "logs" mkdir "logs"

start "" ".venv\Scripts\pythonw.exe" "app_gui.py"
exit /b 0

:installation_incomplete
echo.
echo L'installation est incomplete : le dossier .venv est introuvable.
echo Double-cliquez d'abord sur "Installer_Windows.bat" (une seule fois).
echo.
pause
exit /b 1
