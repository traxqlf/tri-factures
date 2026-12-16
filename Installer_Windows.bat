@echo off
chcp 65001 >nul
setlocal EnableExtensions
cd /d "%~dp0"
title Installation - Tri Automatique des Factures

echo ============================================================
echo   Installation du Tri Automatique des Factures - Windows 11
echo ============================================================
echo.
echo Ce fichier prepare le logiciel sur cet ordinateur.
echo Vous n'aurez a le faire qu'une seule fois.
echo.

REM ---------------------------------------------------------------- 1. Python
echo [1/4] Recherche de Python...
set "PYTHON="
py -3 -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 9)" >nul 2>&1
if not errorlevel 1 set "PYTHON=py -3"
if not defined PYTHON (
    python -c "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 9)" >nul 2>&1
    if not errorlevel 1 set "PYTHON=python"
)
if not defined PYTHON goto python_absent
echo       OK : Python est present.
echo.

REM ------------------------------------------------------------------ 2. Venv
echo [2/4] Preparation de l'environnement du logiciel...
if exist ".venv\Scripts\python.exe" (
    echo       Deja prepare : rien a refaire.
) else (
    %PYTHON% -m venv .venv
    if errorlevel 1 goto venv_echec
    if not exist ".venv\Scripts\python.exe" goto venv_echec
    echo       OK : environnement cree.
)
echo.

REM ------------------------------------------------------------ 3. Composants
echo [3/4] Installation des composants (quelques minutes)...
echo       Internet doit rester connecte pendant cette etape.
echo.
if not exist "requirements.txt" goto fichier_absent
".venv\Scripts\python.exe" -m pip install --upgrade pip --disable-pip-version-check
if errorlevel 1 goto pip_echec
".venv\Scripts\python.exe" -m pip install -r "requirements.txt" --disable-pip-version-check
if errorlevel 1 goto pip_echec
if not exist "logs" mkdir "logs"
echo.
echo       OK : composants installes.
echo.

REM --------------------------------------------------------------- 4. WebView2
echo [4/4] Verification de l'affichage a l'ecran...
set "WEBVIEW2="
reg query "HKLM\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}" /v pv >nul 2>&1 && set "WEBVIEW2=1"
if not defined WEBVIEW2 reg query "HKLM\SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}" /v pv >nul 2>&1 && set "WEBVIEW2=1"
if not defined WEBVIEW2 reg query "HKCU\SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}" /v pv >nul 2>&1 && set "WEBVIEW2=1"
if not defined WEBVIEW2 goto webview_absent
echo       OK : le composant d'affichage de Windows est present.
echo.

echo ============================================================
echo   Installation terminee.
echo ============================================================
echo.
echo Pour ouvrir le logiciel la prochaine fois :
echo   double-cliquez sur "Lancer_Tri_Factures.bat".
echo.
choice /C ON /N /M "Ouvrir le logiciel maintenant ? [O]ui ou [N]on : "
if errorlevel 2 goto fin
start "" ".venv\Scripts\pythonw.exe" "app_gui.py"
:fin
echo.
pause
exit /b 0

REM --------------------------------------------------------------- Erreurs
:python_absent
echo.
echo   Python n'est pas installe sur cet ordinateur.
echo.
echo   Telechargez gratuitement Python 3 sur python.org.
echo   Pendant l'installation, cochez la case
echo   "Add python.exe to PATH", puis relancez ce fichier.
echo.
start "" "https://www.python.org/downloads/windows/"
pause
exit /b 1

:fichier_absent
echo.
echo   Le fichier "requirements.txt" est introuvable.
echo   Verifiez que ce fichier se trouve bien dans le dossier du logiciel,
echo   a cote de "app_gui.py", puis relancez l'installation.
echo.
pause
exit /b 1

:venv_echec
echo.
echo   L'environnement du logiciel n'a pas pu etre cree.
echo.
echo   Causes possibles : dossier en lecture seule, antivirus trop strict,
echo   ou espace disque insuffisant.
echo   Deplacez le dossier du logiciel dans Documents, puis relancez ce fichier.
echo.
pause
exit /b 1

:pip_echec
echo.
echo   L'installation des composants n'a pas abouti.
echo.
echo   Verifiez votre connexion Internet, puis relancez ce fichier.
echo   Si le probleme persiste, un antivirus ou un pare-feu bloque peut-etre
echo   le telechargement : autorisez Python, puis reessayez.
echo.
pause
exit /b 1

:webview_absent
echo.
echo   Le composant d'affichage de Windows est manquant.
echo.
echo   Sans lui, la fenetre du logiciel ne peut pas s'ouvrir.
echo   Une page Microsoft va s'ouvrir : installez
echo   "Microsoft Edge WebView2 Runtime" (c'est gratuit),
echo   puis relancez ce fichier d'installation.
echo.
start "" "https://go.microsoft.com/fwlink/p/?LinkId=2124703"
pause
exit /b 1
