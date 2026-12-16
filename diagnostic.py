#!/usr/bin/env python3
"""Verification complete de l'installation, a lancer sur l'ordinateur du magasin.

Le programme ne modifie rien de durable :
- il lit les dossiers, les classeurs et les reglages ;
- sous Windows, il cree une tache planifiee de test (nom termine par _TEST),
  verifie qu'elle fonctionne, puis la supprime. La vraie tache quotidienne de
  l'utilisateur n'est jamais touchee ;
- il ouvre une petite fenetre de demonstration pendant deux secondes pour
  confirmer que l'affichage fonctionne.

Le compte rendu est ecrit dans diagnostic_windows.txt, a la racine du
logiciel : il suffit de l'envoyer pour faire corriger ce qui ne va pas.
"""

from __future__ import annotations

import argparse
import importlib
import platform
import subprocess
import sys
import tempfile
import textwrap
import time
from pathlib import Path

RACINE = Path(__file__).resolve().parent
FICHIER_RAPPORT = RACINE / "diagnostic_windows.txt"

OK = "OK"
ATTENTION = "ATTENTION"
PROBLEME = "PROBLEME"

#: Bibliotheques indispensables, avec leur nom simple pour le compte rendu.
BIBLIOTHEQUES = (
    ("webview", "affichage de la fenetre"),
    ("openpyxl", "tableaux Excel"),
    ("dotenv", "fichier de configuration"),
    ("pydantic", "controle des donnees"),
    ("pypdf", "lecture des PDF"),
    ("google.genai", "lecture des factures par Google"),
    ("anthropic", "lecture des factures par Claude (facultatif)"),
    ("facturx", "factures electroniques Factur-X"),
)

FICHIERS_ATTENDUS = (
    ("app_gui.py", "programme principal"),
    ("main.py", "moteur de tri"),
    ("tri_planifie.py", "tri automatique"),
    ("requirements.txt", "liste des composants"),
    ("ui/index.html", "fenetre du logiciel"),
    ("ui/app.js", "commandes de la fenetre"),
    ("ui/style.css", "mise en page"),
)

#: Identifiant du composant d'affichage WebView2 dans le registre Windows.
CLE_WEBVIEW2 = r"Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"

#: Version de WebView2 a partir de laquelle l'affichage est au mieux : barres de
#: defilement fines, menu deroulant du service lisible, controles natifs clairs.
#: En dessous, le logiciel fonctionne encore, mais moins joliment.
WEBVIEW2_CONSEILLE = 121


class Rapport:
    """Compte rendu lisible : une ligne par verification, plus les anomalies."""

    def __init__(self) -> None:
        self.lignes: list[str] = []
        self.problemes: list[str] = []
        self.remarques: list[str] = []

    def titre(self, texte: str) -> None:
        self.lignes.append("")
        self.lignes.append(texte)
        self.lignes.append("-" * len(texte))

    def ajouter(self, niveau: str, intitule: str, detail: str = "") -> None:
        marque = {OK: "[OK]        ", ATTENTION: "[ATTENTION] ", PROBLEME: "[PROBLEME] "}[niveau]
        ligne = f"{marque}{intitule}"
        if detail:
            ligne += f" : {detail}"
        self.lignes.append(ligne)
        if niveau == PROBLEME:
            self.problemes.append(f"{intitule}{f' : {detail}' if detail else ''}")
        elif niveau == ATTENTION:
            self.remarques.append(f"{intitule}{f' : {detail}' if detail else ''}")

    def texte(self) -> str:
        entete = [
            "Compte rendu de verification - Tri Automatique des Factures",
            f"Date      : {time.strftime('%d/%m/%Y a %H:%M')}",
            f"Ordinateur: {platform.node()}",
            "Contenu   : etat du logiciel + fin des journaux (votre adresse e-mail peut y figurer)",
        ]
        if self.problemes:
            resume = f"Resultat  : {len(self.problemes)} probleme(s) a corriger"
            if self.remarques:
                resume += f", {len(self.remarques)} remarque(s) sans gravite"
            entete.append(resume + ".")
        elif self.remarques:
            entete.append(
                f"Resultat  : rien de casse, {len(self.remarques)} remarque(s) seulement."
            )
        else:
            entete.append("Resultat  : tout va bien, aucune anomalie detectee.")
        return "\n".join(entete + self.lignes) + "\n"


# ---------------------------------------------------------------------------
# Verifications
# ---------------------------------------------------------------------------
def _verifier_systeme(rapport: Rapport) -> None:
    rapport.titre("1. Ordinateur et Python")
    rapport.ajouter(
        OK,
        "Systeme",
        f"{platform.system()} {platform.release()} ({platform.machine()})",
    )
    if sys.version_info < (3, 10):
        niveau = PROBLEME
    else:
        niveau = OK
    rapport.ajouter(niveau, "Python", platform.python_version())
    dans_venv = sys.prefix != getattr(sys, "base_prefix", sys.prefix)
    rapport.ajouter(
        OK if dans_venv else ATTENTION,
        "Environnement du logiciel",
        str(Path(sys.prefix)) if dans_venv else "Python general (installez avec Installer_Windows.bat)",
    )


def _verifier_fichiers(rapport: Rapport) -> None:
    rapport.titre("2. Fichiers du logiciel")
    manquants = 0
    for nom, role in FICHIERS_ATTENDUS:
        chemin = RACINE / nom
        if chemin.is_file():
            rapport.ajouter(OK, role, nom)
        else:
            manquants += 1
            rapport.ajouter(PROBLEME, role, f"{nom} introuvable")
    if manquants:
        return

    # Ecriture reelle, avec un nom accentue comme ceux que le logiciel fabrique.
    try:
        with tempfile.NamedTemporaryFile(
            "w", encoding="utf-8", suffix="_éà.txt", dir=RACINE, delete=False
        ) as flux:
            flux.write("test d'écriture accentuée")
            essai = Path(flux.name)
        essai.unlink()
        rapport.ajouter(OK, "Ecriture dans le dossier du logiciel")
    except OSError as exc:
        rapport.ajouter(PROBLEME, "Ecriture dans le dossier du logiciel", str(exc))


def _verifier_bibliotheques(rapport: Rapport) -> None:
    rapport.titre("3. Composants installes")
    from importlib import metadata

    for module, role in BIBLIOTHEQUES:
        try:
            importlib.import_module(module)
        except Exception as exc:
            # Claude est facultatif : une absence n'empeche pas de travailler.
            niveau = ATTENTION if module == "anthropic" else PROBLEME
            rapport.ajouter(niveau, role, f"{module} : {type(exc).__name__}")
            continue
        # La version exacte aide a reproduire un probleme sur un autre poste.
        try:
            version = metadata.version(module.split(".")[0].replace("_", "-"))
        except Exception:
            version = "?"
        rapport.ajouter(OK, role, f"{module} {version}")


def _version_webview2() -> str:
    """Version installee du composant d'affichage, ou chaine vide."""
    try:
        import winreg
    except ImportError:  # pragma: no cover - hors Windows
        return ""

    emplacements = (
        (winreg.HKEY_LOCAL_MACHINE, rf"SOFTWARE\WOW6432Node\{CLE_WEBVIEW2}"),
        (winreg.HKEY_LOCAL_MACHINE, rf"SOFTWARE\{CLE_WEBVIEW2}"),
        (winreg.HKEY_CURRENT_USER, rf"SOFTWARE\{CLE_WEBVIEW2}"),
    )
    for ruche, chemin in emplacements:
        try:
            with winreg.OpenKey(ruche, chemin) as cle:
                version, _ = winreg.QueryValueEx(cle, "pv")
                return str(version)
        except OSError:
            continue
    return ""


def _ecran_windows() -> tuple[int, int, int, int, int]:
    """Ecran, zone utile et echelle Windows.

    Returns:
        (largeur, hauteur, zone largeur, zone hauteur, points par pouce)
        Tous les chiffres sont dans le meme repere que la fenetre du logiciel.
    """
    import ctypes
    from ctypes import wintypes

    user32 = ctypes.windll.user32  # type: ignore[attr-defined]
    largeur = int(user32.GetSystemMetrics(0) or 0)
    hauteur = int(user32.GetSystemMetrics(1) or 0)

    zone = wintypes.RECT()
    # SPI_GETWORKAREA : ecran sans la barre des taches.
    ok = user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(zone), 0)
    if ok and zone.right > zone.left and zone.bottom > zone.top:
        zone_largeur = int(zone.right - zone.left)
        zone_hauteur = int(zone.bottom - zone.top)
    else:
        zone_largeur, zone_hauteur = largeur, hauteur

    # L'echelle choisie dans Windows (Parametres > Affichage) est ecrite ici.
    dpi = 0
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Control Panel\Desktop\WindowMetrics") as cle:
            dpi = int(winreg.QueryValueEx(cle, "AppliedDPI")[0])
    except Exception:
        dpi = 0
    if dpi <= 0:
        try:
            dpi = int(user32.GetDpiForSystem())
        except Exception:
            dpi = 0
    return largeur, hauteur, zone_largeur, zone_hauteur, dpi


def _verifier_webview2(rapport: Rapport) -> None:
    rapport.titre("4. Affichage des fenetres (WebView2 et ecran)")
    if platform.system() != "Windows":
        rapport.ajouter(ATTENTION, "WebView2", "verification reservee a Windows")
        rapport.ajouter(
            ATTENTION, "Ecran et agrandissement", "verification reservee a Windows"
        )
        return

    version = _version_webview2()
    if not version:
        rapport.ajouter(
            PROBLEME,
            "WebView2",
            "composant absent : installez « Microsoft Edge WebView2 Runtime »",
        )
    else:
        try:
            majeur = int(version.split(".")[0])
        except ValueError:
            majeur = 0
        if majeur and majeur < WEBVIEW2_CONSEILLE:
            rapport.ajouter(
                ATTENTION,
                "WebView2",
                f"version {version} : mettez a jour le composant "
                "« Microsoft Edge WebView2 Runtime » pour un affichage plus soigne",
            )
        else:
            rapport.ajouter(OK, "WebView2", f"version {version}")

    try:
        largeur, hauteur, zone_largeur, zone_hauteur, dpi = _ecran_windows()
    except Exception as exc:  # pragma: no cover - defensive
        rapport.ajouter(ATTENTION, "Ecran", f"illisible : {type(exc).__name__}")
        return

    rapport.ajouter(
        OK if largeur >= 1280 and hauteur >= 720 else ATTENTION,
        "Ecran",
        f"{largeur} x {hauteur} pixels (zone utile {zone_largeur} x {zone_hauteur})",
    )
    if dpi <= 0:
        rapport.ajouter(ATTENTION, "Agrandissement", "illisible sur cet ordinateur")
        return
    echelle = round(dpi / 96 * 100)
    detail = f"{echelle} %"
    if echelle > 125:
        detail += " : l'interface est agrandie, verifiez que la fenetre tient en entier"
    elif echelle < 100:
        detail += " : l'interface est reduite, les textes seront petits"
    rapport.ajouter(OK if 100 <= echelle <= 125 else ATTENTION, "Agrandissement", detail)


def _verifier_fenetre(rapport: Rapport) -> None:
    """Ouvre une fenetre de demonstration deux secondes, puis la referme."""
    rapport.titre("5. Ouverture d'une fenetre")
    harnais = textwrap.dedent(
        """
        import threading
        import webview

        def preparer(fenetre):
            threading.Timer(2.0, fenetre.destroy).start()

        fenetre = webview.create_window("Test d'affichage", html="<h1>Test</h1>")
        fenetre.events.loaded += lambda: preparer(fenetre)
        webview.start(debug=False)
        print("AFFICHAGE OK")
        """
    )
    try:
        with tempfile.TemporaryDirectory() as dossier:
            script = Path(dossier) / "essai_fenetre.py"
            script.write_text(harnais, encoding="utf-8")
            resultat = subprocess.run(
                [sys.executable, str(script)],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=60,
            )
    except subprocess.TimeoutExpired:
        rapport.ajouter(PROBLEME, "Fenetre", "elle ne s'est pas fermee : affichage bloque")
        return
    except OSError as exc:
        rapport.ajouter(PROBLEME, "Fenetre", str(exc))
        return

    if resultat.returncode == 0 and "AFFICHAGE OK" in (resultat.stdout or ""):
        rapport.ajouter(OK, "Fenetre", "elle s'ouvre et se ferme normalement")
        return
    detail = (resultat.stderr or resultat.stdout or "").strip().splitlines()
    rapport.ajouter(
        PROBLEME,
        "Fenetre",
        detail[-1][:200] if detail else f"code de sortie {resultat.returncode}",
    )


def _verifier_tri_automatique(rapport: Rapport) -> None:
    rapport.titre("6. Tri automatique quotidien")
    try:
        from src import planificateur
    except Exception as exc:
        rapport.ajouter(PROBLEME, "Tri automatique", f"module illisible : {exc}")
        return

    if not planificateur.disponible():
        rapport.ajouter(ATTENTION, "Tri automatique", "non disponible sur cet ordinateur")
        return

    actif = planificateur.actif()
    heure = planificateur.heure()
    rapport.ajouter(
        OK if actif else ATTENTION,
        "Tri automatique choisi par l'utilisateur",
        f"active a {heure[0]:02d}:{heure[1]:02d}" if actif else "desactive",
    )

    if platform.system() != "Windows":
        rapport.ajouter(ATTENTION, "Tache planifiee", "essai d'ecriture reserve a Windows")
        return

    # Essai complet sur une tache de test : la vraie tache reste intacte.
    nom_reel = planificateur.NOM_TACHE_WINDOWS
    planificateur.NOM_TACHE_WINDOWS = f"{nom_reel}_TEST"
    try:
        ok, message = planificateur.activer(3, 7)
        rapport.ajouter(OK if ok else PROBLEME, "Creation de la tache planifiee", message)
        if not ok:
            return
        lue = planificateur.heure()
        rapport.ajouter(
            OK if lue == (3, 7) else PROBLEME,
            "Heure relue dans le Planificateur de taches",
            f"{lue[0]:02d}:{lue[1]:02d}",
        )
        rapport.ajouter(
            OK if planificateur.actif() else PROBLEME,
            "Tache visible par Windows",
        )
        arrete, message_arret = planificateur.desactiver()
        restante = planificateur.actif()
        rapport.ajouter(
            OK if arrete and not restante else PROBLEME,
            "Suppression de la tache de test",
            "tache encore presente" if restante else message_arret,
        )
    except Exception as exc:
        rapport.ajouter(PROBLEME, "Tache planifiee", f"{type(exc).__name__} : {exc}")
    finally:
        planificateur.NOM_TACHE_WINDOWS = nom_reel


def _verifier_donnees(rapport: Rapport) -> None:
    rapport.titre("7. Dossiers et tableaux du logiciel")
    try:
        from src.config import DB_PATH
        from src.settings import Reglages
    except Exception as exc:
        rapport.ajouter(PROBLEME, "Reglages", f"illisibles : {exc}")
        return

    try:
        chemins = Reglages().chemins()
    except Exception as exc:
        rapport.ajouter(PROBLEME, "Reglages", f"illisibles : {exc}")
        return

    for nom, dossier in (
        ("Dossier d'arrivee", chemins.entree),
        ("Dossier de rangement", chemins.archives),
        ("Dossier du comptable", chemins.comptable),
    ):
        rapport.ajouter(
            OK if dossier.is_dir() else ATTENTION,
            nom,
            str(dossier) if dossier.is_dir() else f"absent : {dossier}",
        )

    rapport.ajouter(
        OK if DB_PATH.is_file() else ATTENTION,
        "Base des factures",
        f"{DB_PATH.name} ({DB_PATH.stat().st_size // 1024} Ko)"
        if DB_PATH.is_file()
        else "pas encore creee",
    )

    # Un classeur ouvert dans Excel est verrouille : c'est la panne la plus frequente.
    try:
        from openpyxl import load_workbook

        for nom, classeur in (
            ("Suivi des factures", chemins.suivi_xlsx),
            ("Calcul de la TVA", chemins.tva_xlsx),
        ):
            if not classeur.is_file():
                rapport.ajouter(ATTENTION, nom, "pas encore cree")
                continue
            try:
                with open(classeur, "rb") as flux:
                    flux.read(2048)
                load_workbook(classeur, read_only=True).close()
                rapport.ajouter(OK, nom, classeur.name)
            except PermissionError:
                rapport.ajouter(
                    PROBLEME,
                    nom,
                    "le fichier est ouvert dans Excel : fermez-le puis relancez le tri",
                )
            except Exception as exc:
                rapport.ajouter(PROBLEME, nom, f"illisible : {type(exc).__name__}")
    except ImportError:
        rapport.ajouter(ATTENTION, "Tableaux Excel", "openpyxl absent")


def _ajouter_journaux(rapport: Rapport) -> None:
    """Reprend la fin des journaux : c'est la que se trouve la cause d'une panne."""
    rapport.titre("9. Fin des journaux")
    for nom in ("interface.log", "tri_auto.log", "pipeline.log"):
        chemin = RACINE / "logs" / nom
        if not chemin.is_file():
            rapport.ajouter(OK, nom, "pas encore de journal")
            continue
        try:
            lignes = chemin.read_text(encoding="utf-8", errors="replace").splitlines()
        except OSError as exc:
            rapport.ajouter(ATTENTION, nom, f"illisible : {exc}")
            continue
        rapport.ajouter(OK, nom, f"{len(lignes)} ligne(s)")
        for ligne in lignes[-25:]:
            rapport.lignes.append(f"            {ligne[:200]}")


def _verifier_reglages(rapport: Rapport) -> None:
    rapport.titre("8. Boites de messagerie et cle de lecture")
    try:
        from src.settings import Reglages
    except Exception:
        return
    reglages = Reglages()

    gmail = bool(reglages.gmail_connecte() and reglages.boite_active("gmail"))
    rapport.ajouter(
        OK if gmail else ATTENTION,
        "Boite Gmail",
        "connectee et active" if gmail else "non connectee (facultatif)",
    )
    outlook = reglages.boite_active("outlook")
    rapport.ajouter(
        OK if outlook else ATTENTION,
        "Boite Outlook",
        "notee comme active" if outlook else "non active",
    )
    cle = bool(reglages.cle_pour())
    rapport.ajouter(
        OK if cle else PROBLEME,
        "Cle de lecture des factures",
        "enregistree" if cle else "absente : la lecture par l'IA ne peut pas fonctionner",
    )
    rapport.ajouter(
        OK,
        "Date de depart des recherches",
        str(reglages.recherche_depuis() or "non definie"),
    )


# ---------------------------------------------------------------------------
# Point d'entree
# ---------------------------------------------------------------------------
def main() -> int:
    parser = argparse.ArgumentParser(description="Verifie l'installation du logiciel.")
    parser.add_argument(
        "--sans-fenetre",
        action="store_true",
        help="ne pas ouvrir de fenetre de demonstration",
    )
    options = parser.parse_args()

    rapport = Rapport()
    print("Verification en cours, patientez une minute...\n")

    _verifier_systeme(rapport)
    _verifier_fichiers(rapport)
    _verifier_bibliotheques(rapport)
    _verifier_webview2(rapport)
    if options.sans_fenetre:
        rapport.titre("5. Ouverture d'une fenetre")
        rapport.ajouter(ATTENTION, "Fenetre", "verification non demandee")
    else:
        _verifier_fenetre(rapport)
    _verifier_tri_automatique(rapport)
    _verifier_donnees(rapport)
    _verifier_reglages(rapport)
    _ajouter_journaux(rapport)

    contenu = rapport.texte()
    try:
        FICHIER_RAPPORT.write_text(contenu, encoding="utf-8-sig")
    except OSError as exc:
        print(f"Le compte rendu n'a pas pu etre ecrit : {exc}")
    print(contenu)
    print(f"Compte rendu enregistre dans : {FICHIER_RAPPORT}")
    return 1 if any(ligne.startswith(f"[{PROBLEME}]") for ligne in rapport.lignes) else 0


if __name__ == "__main__":
    raise SystemExit(main())
