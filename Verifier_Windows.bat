@echo off
chcp 65001 >nul
setlocal EnableExtensions
cd /d "%~dp0"
title Verification - Tri Automatique des Factures

echo ============================================================
echo   Verification du logiciel - Windows 11
echo ============================================================
echo.
echo Ce controle ne supprime rien et ne change aucun reglage.
echo Une petite fenetre de test va s'ouvrir deux secondes.
echo.

if not exist ".venv\Scripts\python.exe" goto pas_installe

echo Verification en cours, patientez une minute...
echo.
".venv\Scripts\python.exe" "diagnostic.py"
set "CODE=%ERRORLEVEL%"
echo.
echo ------------------------------------------------------------
if "%CODE%"=="0" (
    echo Resultat : aucun probleme bloquant.
) else (
    echo Resultat : des problemes sont signales, ils sont marques PROBLEME.
)
echo.
echo Le compte rendu est enregistre dans :
echo   diagnostic_windows.txt
echo.
echo Envoyez ce fichier pour faire corriger ce qui ne va pas.
echo Il reprend la fin des journaux : votre adresse de messagerie
echo peut y apparaitre.
echo.
pause
exit /b 0

:pas_installe
echo.
echo   Le logiciel n'est pas encore installe sur cet ordinateur.
echo   Double-cliquez d'abord sur "Installer_Windows.bat",
echo   puis relancez ce fichier.
echo.
pause
exit /b 1
