"""Tri automatique quotidien, a heure fixe, sans ouvrir la fenetre.

Le systeme sait lancer un petit programme a une heure donnee, meme quand
l'application est fermee : « agent de lancement » (LaunchAgent) sur macOS,
« tache planifiee » (Planificateur de taches) sur Windows. Ce module :

1. declare ce lancement aupres du systeme ;
2. l'active ou le retire ;
3. relit l'heure choisie et le resultat du dernier tri automatique.

Le programme lance n'est pas l'interface mais `tri_planifie.py`, qui execute le
pipeline avec les memes reglages que l'application. Le resultat est depose dans
`config/dernier_tri_auto.json` pour que la fenetre l'affiche a la prochaine
ouverture.

Si l'ordinateur est eteint ou en veille a l'heure prevue, le tri est lance au
rallumage : il n'est jamais perdu.
"""

from __future__ import annotations

import json
import logging
import os
import plistlib
import re
import subprocess
import sys
from datetime import datetime, timedelta
from pathlib import Path
from typing import TYPE_CHECKING, Any

from src.config import CONFIG_DIR, LOG_DIR, RACINE

if TYPE_CHECKING:  # evite un import circulaire au chargement
    from src import pipeline

logger = logging.getLogger(__name__)

#: Nom interne du lancement quotidien (unique sur le Mac).
LABEL = "com.trifactures.triquotidien"

#: Dossier des lancements personnels de l'utilisateur macOS.
AGENTS_DIR = Path.home() / "Library" / "LaunchAgents"
PLIST = AGENTS_DIR / f"{LABEL}.plist"

#: Nom de la tache planifiee sous Windows (visible dans le Planificateur de taches).
NOM_TACHE_WINDOWS = "TriFacturesQuotidien"

#: Compte rendu du dernier tri automatique (lu par l'interface).
FICHIER_RESULTAT = CONFIG_DIR / "dernier_tri_auto.json"

#: Heure proposee quand rien n'a encore ete choisi.
HEURE_DEFAUT = (18, 0)

JOURS = ("lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi", "dimanche")


# ---------------------------------------------------------------------------
# Etat et heure choisie
# ---------------------------------------------------------------------------
def _sur_windows() -> bool:
    return sys.platform.startswith("win")


def disponible() -> bool:
    """Vrai si le systeme sait lancer un programme a heure fixe."""
    return sys.platform == "darwin" or _sur_windows()


# ---------------------------------------------------------------------------
# Windows : Planificateur de taches
# ---------------------------------------------------------------------------
#: Evite qu'une fenetre noire clignote : l'application tourne sans console.
_SANS_FENETRE = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def _powershell(script: str) -> subprocess.CompletedProcess[str] | None:
    """Execute une courte commande PowerShell sans jamais faire echouer l'application."""
    try:
        return subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                script,
            ],
            capture_output=True,
            text=True,
            timeout=90,
            creationflags=_SANS_FENETRE,
        )
    except (OSError, subprocess.SubprocessError) as exc:
        logger.warning("Commande PowerShell impossible : %s", exc)
        return None


def _schtasks(arguments: list[str]) -> tuple[int, bytes]:
    """Interroge le Planificateur de taches (bien plus rapide que PowerShell)."""
    try:
        resultat = subprocess.run(
            ["schtasks", *arguments],
            capture_output=True,
            timeout=30,
            creationflags=_SANS_FENETRE,
        )
        return resultat.returncode, resultat.stdout or b""
    except (OSError, subprocess.SubprocessError) as exc:
        logger.debug("Commande schtasks impossible : %s", exc)
        return 1, b""


def _texte_xml(donnees: bytes) -> str:
    """Texte de la tache : l'encodage varie selon la version de Windows."""
    if b"\x00" in donnees[:200]:  # XML de Windows en UTF-16
        return donnees.decode("utf-16-le", errors="replace")
    return donnees.decode("utf-8", errors="replace")


def _ps_texte(valeur: str) -> str:
    """Chaine litterale PowerShell (entre apostrophes, apostrophes doublees)."""
    return "'" + str(valeur).replace("'", "''") + "'"


def _python_sans_console() -> str:
    """Chemin de pythonw.exe : aucune fenetre noire ne s'ouvre a l'heure du tri."""
    executable = Path(sys.executable)
    pythonw = executable.with_name("pythonw.exe")
    return str(pythonw if pythonw.exists() else executable)


def _actif_windows() -> bool:
    code, _ = _schtasks(["/Query", "/TN", NOM_TACHE_WINDOWS])
    return code == 0


def _heure_windows() -> tuple[int, int]:
    code, sortie = _schtasks(["/Query", "/TN", NOM_TACHE_WINDOWS, "/XML"])
    if code != 0:
        return HEURE_DEFAUT
    trouve = re.search(r"<StartBoundary>[^<]*T(\d{2}):(\d{2})", _texte_xml(sortie))
    if not trouve:
        return HEURE_DEFAUT
    return int(trouve.group(1)), int(trouve.group(2))


def _activer_windows(heure_tri: int, minute_tri: int) -> tuple[bool, str]:
    """Cree (ou remplace) la tache quotidienne dans le Planificateur de taches."""
    if not LOG_DIR.exists():
        try:
            LOG_DIR.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            logger.warning("Dossier des journaux non cree : %s", exc)
    script = (
        f"$action = New-ScheduledTaskAction -Execute {_ps_texte(_python_sans_console())} "
        f"-Argument {_ps_texte(str(RACINE / 'tri_planifie.py'))} "
        f"-WorkingDirectory {_ps_texte(str(RACINE))}; "
        f"$trigger = New-ScheduledTaskTrigger -Daily -At {heure_tri:02d}:{minute_tri:02d}; "
        "$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable "
        "-MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Hours 3); "
        f"Register-ScheduledTask -TaskName {_ps_texte(NOM_TACHE_WINDOWS)} -Action $action "
        "-Trigger $trigger -Settings $settings -Description "
        f"{_ps_texte('Tri automatique des factures')} -Force | Out-Null"
    )
    resultat = _powershell(script)
    if resultat is None or resultat.returncode != 0:
        detail = ((resultat.stderr or resultat.stdout) if resultat else "").strip()[:200]
        logger.error("Enregistrement du tri automatique refuse : %s", detail)
        return False, "L'ordinateur a refusé le tri automatique. Réessayez dans un instant."
    if not _actif_windows():
        return False, "L'ordinateur a refusé le tri automatique. Réessayez dans un instant."
    logger.info("Tri automatique actif chaque jour a %02d:%02d", heure_tri, minute_tri)
    return True, f"Tri automatique activé : chaque jour à {heure_tri:02d}:{minute_tri:02d}."


def _desactiver_windows() -> tuple[bool, str]:
    resultat = _powershell(
        f"Unregister-ScheduledTask -TaskName {_ps_texte(NOM_TACHE_WINDOWS)} "
        "-Confirm:$false -ErrorAction SilentlyContinue"
    )
    if resultat is not None and resultat.returncode == 0 and not _actif_windows():
        logger.info("Tri automatique arrete")
        return True, "Tri automatique arrêté : le tri ne se fera plus que sur votre clic."
    logger.error("Retrait du tri automatique refuse")
    return False, "Le tri automatique n'a pas pu être arrêté. Réessayez dans un instant."


def _domaine() -> str:
    """Domaine du systeme pour l'utilisateur courant (ex. « gui/501 »)."""
    return f"gui/{os.getuid()}"


def _launchctl(arguments: list[str]) -> subprocess.CompletedProcess[str] | None:
    """Appelle `launchctl` sans jamais faire echouer l'application."""
    try:
        return subprocess.run(
            ["launchctl", *arguments],
            capture_output=True,
            text=True,
            timeout=20,
        )
    except (OSError, subprocess.SubprocessError) as exc:
        logger.warning("Commande launchctl impossible : %s", exc)
        return None


def actif() -> bool:
    """Vrai si le tri quotidien est bien enregistre aupres du systeme."""
    if _sur_windows():
        return _actif_windows()
    if not disponible() or not PLIST.exists():
        return False
    resultat = _launchctl(["print", f"{_domaine()}/{LABEL}"])
    return resultat is not None and resultat.returncode == 0


def heure() -> tuple[int, int]:
    """Heure (heure, minute) enregistree pour le tri quotidien."""
    if _sur_windows():
        return _heure_windows()
    if not PLIST.exists():
        return HEURE_DEFAUT
    try:
        with PLIST.open("rb") as flux:
            contenu = plistlib.load(flux)
        reglage = contenu.get("StartCalendarInterval") or {}
        return int(reglage.get("Hour", HEURE_DEFAUT[0])), int(reglage.get("Minute", HEURE_DEFAUT[1]))
    except (OSError, plistlib.InvalidFileException, ValueError, TypeError) as exc:
        logger.warning("Lancement quotidien illisible : %s", exc)
        return HEURE_DEFAUT


def _prochaine_fois(heure_tri: int, minute_tri: int) -> str:
    """Texte lisible du prochain tri (ex. « jeudi 10/12/2026 à 18:00 »)."""
    maintenant = datetime.now()
    prochain = maintenant.replace(hour=heure_tri, minute=minute_tri, second=0, microsecond=0)
    if prochain <= maintenant:
        prochain += timedelta(days=1)
    jour = JOURS[prochain.weekday()]
    return f"{jour} {prochain.strftime('%d/%m/%Y')} à {prochain.strftime('%H:%M')}"


# ---------------------------------------------------------------------------
# Activation / desactivation
# ---------------------------------------------------------------------------
def _contenu_plist(heure_tri: int, minute_tri: int) -> dict[str, Any]:
    """Description du lancement quotidien remise a macOS."""
    return {
        "Label": LABEL,
        "ProgramArguments": [sys.executable, str(RACINE / "tri_planifie.py")],
        "WorkingDirectory": str(RACINE),
        "EnvironmentVariables": {"PYTHONUNBUFFERED": "1"},
        "StartCalendarInterval": {"Hour": heure_tri, "Minute": minute_tri},
        "RunAtLoad": False,
        "ProcessType": "Background",
        "LowPriorityIO": True,
        "StandardOutPath": str(LOG_DIR / "tri_auto.log"),
        "StandardErrorPath": str(LOG_DIR / "tri_auto.log"),
    }


def _decharger() -> None:
    """Retire le lancement du systeme s'il y est deja."""
    _launchctl(["bootout", f"{_domaine()}/{LABEL}"])


def _charger() -> bool:
    """Declare le lancement aupres du systeme et verifie qu'il est accepte."""
    resultat = _launchctl(["bootstrap", _domaine(), str(PLIST)])
    if resultat is None or resultat.returncode != 0:
        # Ancienne interface de launchctl, encore valable selon les versions.
        resultat = _launchctl(["load", "-w", str(PLIST)])
    if resultat is None or resultat.returncode != 0:
        detail = (resultat.stderr or resultat.stdout or "").strip()[:200] if resultat else ""
        logger.error("Enregistrement du tri automatique refuse : %s", detail)
        return False
    return True


def activer(heure_tri: int, minute_tri: int) -> tuple[bool, str]:
    """Active le tri quotidien a l'heure demandee.

    Returns:
        (succes, message en francais simple a afficher)
    """
    if not disponible():
        return False, "Le tri automatique n'est pas disponible sur cet ordinateur."
    try:
        heure_tri = int(heure_tri)
        minute_tri = int(minute_tri)
    except (TypeError, ValueError):
        return False, "L'heure choisie n'est pas valable."

    if not 0 <= heure_tri <= 23 or not 0 <= minute_tri <= 59:
        return False, "L'heure choisie n'est pas valable."

    if _sur_windows():
        return _activer_windows(heure_tri, minute_tri)

    try:
        AGENTS_DIR.mkdir(parents=True, exist_ok=True)
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        temporaire = PLIST.with_name(PLIST.name + ".tmp")
        with temporaire.open("wb") as flux:
            plistlib.dump(_contenu_plist(heure_tri, minute_tri), flux)
        os.replace(temporaire, PLIST)
    except OSError as exc:
        logger.error("Ecriture du tri automatique impossible : %s", exc)
        return False, "L'ordinateur n'a pas autorise l'enregistrement. Réessayez dans un instant."

    _decharger()
    if not _charger():
        PLIST.unlink(missing_ok=True)
        _decharger()
        return False, "L'ordinateur a refusé le tri automatique. Réessayez dans un instant."

    logger.info("Tri automatique actif chaque jour a %02d:%02d", heure_tri, minute_tri)
    return True, f"Tri automatique activé : chaque jour à {heure_tri:02d}:{minute_tri:02d}."


def desactiver() -> tuple[bool, str]:
    """Arrete le tri quotidien (l'application reste utilisable a la main)."""
    if _sur_windows():
        return _desactiver_windows()
    erreur: str | None = None
    try:
        _decharger()
        PLIST.unlink(missing_ok=True)
    except OSError as exc:
        logger.error("Retrait du tri automatique impossible : %s", exc)
        erreur = str(exc)

    if erreur or actif():
        return False, "Le tri automatique n'a pas pu être arrêté. Réessayez dans un instant."
    logger.info("Tri automatique arrete")
    return True, "Tri automatique arrêté : le tri ne se fera plus que sur votre clic."


# ---------------------------------------------------------------------------
# Compte rendu du dernier tri automatique
# ---------------------------------------------------------------------------
def _texte_resume(donnees: dict[str, Any]) -> str:
    """Phrase lisible : « 3 factures rangées, 1 à vérifier »."""
    factures = int(donnees.get("factures", 0) or 0)
    doublons = int(donnees.get("doublons", 0) or 0)
    ecartes = int(donnees.get("ecartes", 0) or 0)
    a_valider = int(donnees.get("a_valider", 0) or 0)
    a_verifier = int(donnees.get("a_verifier", 0) or 0)
    erreurs = int(donnees.get("erreurs", 0) or 0)

    morceaux: list[str] = []
    if factures:
        morceaux.append(f"{factures} facture{'s' if factures > 1 else ''} rangée{'s' if factures > 1 else ''}")
    if doublons:
        morceaux.append(f"{doublons} doublon{'s' if doublons > 1 else ''} ignoré{'s' if doublons > 1 else ''}")
    if ecartes:
        morceaux.append(f"{ecartes} document{'s' if ecartes > 1 else ''} écarté{'s' if ecartes > 1 else ''}")
    if a_valider:
        morceaux.append(f"{a_valider} facture{'s' if a_valider > 1 else ''} à valider")
    if a_verifier:
        morceaux.append(f"{a_verifier} facture{'s' if a_verifier > 1 else ''} à vérifier")
    if erreurs:
        morceaux.append(f"{erreurs} fichier{'s' if erreurs > 1 else ''} non traité{'s' if erreurs > 1 else ''}")
    if not morceaux:
        return "Aucune nouvelle facture"
    return ", ".join(morceaux)


def _compteurs_a_decider(bilan: "pipeline.Bilan") -> tuple[int, int]:
    """(factures à valider, PDF restés à vérifier) d'un bilan."""
    nb_a_valider = getattr(bilan, "nb_a_valider", None)
    nb_a_verifier = getattr(bilan, "nb_a_verifier", None)
    if nb_a_valider is not None and nb_a_verifier is not None:
        return int(nb_a_valider), int(nb_a_verifier)
    return len(getattr(bilan, "a_valider", []) or []), len(bilan.a_verifier)


def noter_resultat(bilan: "pipeline.Bilan") -> None:
    """Enregistre le compte rendu du tri automatique pour l'interface."""
    avertissements = [
        str(avertissement).strip()
        for avertissement in getattr(bilan, "avertissements", [])
        if str(avertissement).strip()
    ]
    nb_a_valider, nb_a_verifier = _compteurs_a_decider(bilan)
    donnees = {
        "quand": datetime.now().isoformat(timespec="seconds"),
        "factures": len(bilan.archives),
        "doublons": len(bilan.doublons),
        "ecartes": len(bilan.ecartes),
        "a_verifier": nb_a_verifier,
        "a_valider": nb_a_valider,
        "erreurs": len(bilan.erreurs),
        "message": " ".join(avertissements)[:300],
    }
    _ecrire_resultat(donnees)


def noter_echec(message: str) -> None:
    """Enregistre un tri automatique qui n'a pas pu aller au bout."""
    _ecrire_resultat(
        {
            "quand": datetime.now().isoformat(timespec="seconds"),
            "factures": 0,
            "doublons": 0,
            "ecartes": 0,
            "a_verifier": 0,
            "a_valider": 0,
            "erreurs": 1,
            "message": (message or "").strip()[:300],
        }
    )


def _ecrire_resultat(donnees: dict[str, Any]) -> None:
    try:
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        temporaire = FICHIER_RESULTAT.with_name(FICHIER_RESULTAT.name + ".tmp")
        with temporaire.open("w", encoding="utf-8") as flux:
            json.dump(donnees, flux, ensure_ascii=False, indent=2)
        os.replace(temporaire, FICHIER_RESULTAT)
    except OSError as exc:
        logger.warning("Compte rendu du tri automatique non ecrit : %s", exc)


def lire_resultat() -> dict[str, str]:
    """Dernier tri automatique, en cles directement utilisables par l'interface."""
    vide = {
        "auto_dernier": "",
        "auto_dernier_texte": "",
        "auto_dernier_erreur": "",
    }
    try:
        with FICHIER_RESULTAT.open("r", encoding="utf-8") as flux:
            donnees = json.load(flux)
        if not isinstance(donnees, dict):
            return vide
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return vide

    iso = str(donnees.get("quand") or "")
    quand = ""
    if iso:
        try:
            moment = datetime.fromisoformat(iso)
            quand = moment.strftime("%d/%m/%Y à %H:%M")
        except ValueError:
            quand = iso

    texte = _texte_resume(donnees) if quand else ""
    if texte and quand:
        texte = f"{quand} — {texte}"
    return {
        "auto_dernier": iso,
        "auto_dernier_texte": texte,
        "auto_dernier_erreur": str(donnees.get("message") or ""),
    }


def notifier_resultat(bilan: "pipeline.Bilan") -> None:
    """Affiche une petite notification macOS a la fin du tri automatique.

    Windows n'a pas d'equivalent simple : le compte rendu reste visible dans
    l'interface (« Dernier tri automatique ») et dans logs/tri_auto.log.
    """
    if sys.platform != "darwin":
        return
    nb_a_valider, nb_a_verifier = _compteurs_a_decider(bilan)
    texte = _texte_resume(
        {
            "factures": len(bilan.archives),
            "doublons": len(bilan.doublons),
            "ecartes": len(bilan.ecartes),
            "a_verifier": nb_a_verifier,
            "a_valider": nb_a_valider,
            "erreurs": len(bilan.erreurs),
        }
    )
    script = (
        f'display notification "{texte}" '
        'with title "Tri des factures" '
        'subtitle "Le tri automatique a terminé."'
    )
    try:
        subprocess.run(
            ["osascript", "-e", script],
            capture_output=True,
            text=True,
            timeout=15,
        )
    except (OSError, subprocess.SubprocessError):
        logger.debug("Notification macOS impossible", exc_info=True)


def etat() -> dict[str, Any]:
    """Tout ce que l'interface affiche sur le tri automatique."""
    heure_tri, minute_tri = heure()
    en_marche = actif()
    return {
        "auto_disponible": disponible(),
        "auto_actif": en_marche,
        "auto_heure": f"{heure_tri:02d}:{minute_tri:02d}",
        "auto_prochain": _prochaine_fois(heure_tri, minute_tri) if en_marche else "",
        **lire_resultat(),
    }
