"""Rapport d'execution JSON d'un tri.

Un fichier par tri reel (hors simulation) est ecrit dans `data/rapports/` :
`execution_0001.json`, `execution_0002.json`, etc. Il resume le numero
d'execution, la date, les fichiers lus, les resultats par categorie, les
totaux et les avertissements. Le fichier est ecrit en une seule fois : un
rapport n'est jamais a moitie ecrit.
"""

from __future__ import annotations

import json
import logging
import re
from datetime import datetime
from pathlib import Path
from typing import TYPE_CHECKING, Any

from src import ecriture_atomique, permissions
from src.config import Chemins

if TYPE_CHECKING:
    from src.pipeline import Bilan

logger = logging.getLogger(__name__)

DOSSIER_RAPPORTS = "rapports"
FICHIER_COMPTEUR = "compteur.txt"
_MOTIF_FICHIER = re.compile(r"^execution_(\d+)\.json$")


def dossier_rapports(chemins: Chemins) -> Path:
    """Dossier des rapports, range a cote de la base des factures."""
    return Path(chemins.base_db).with_name(DOSSIER_RAPPORTS)


def _dernier_numero_enregistre(dossier: Path) -> int:
    try:
        texte = (dossier / FICHIER_COMPTEUR).read_text(encoding="ascii").strip()
        return max(0, int(texte))
    except (OSError, ValueError):
        return 0


def prochain_numero(dossier: Path | str) -> int:
    """Numero suivant, sans reutilisation apres suppression d'un rapport."""
    racine = Path(dossier)
    plus_grand = _dernier_numero_enregistre(racine)
    try:
        elements = list(racine.iterdir())
    except OSError:
        return plus_grand + 1
    for element in elements:
        correspondance = _MOTIF_FICHIER.match(element.name)
        if correspondance is not None:
            plus_grand = max(plus_grand, int(correspondance.group(1)))
    return plus_grand + 1


def construire_rapport(
    bilan: Bilan,
    numero: int,
    moment: datetime | None = None,
    erreur: str = "",
) -> dict[str, Any]:
    """Transforme le bilan d'un tri en rapport JSON structure.

    ``fichiers_lus`` vient du compteur du tri et inclut un avoir differe lu
    une fois meme si le tri s'arrete avant de le classer. Les listes de
    ``fichiers`` donnent le detail par categorie pour le diagnostic.
    """
    acceptes = len(bilan.archives)
    doublons = len(bilan.doublons)
    a_verifier = bilan.nb_a_verifier
    a_valider = bilan.nb_a_valider
    ecartes = len(bilan.ecartes)
    erreurs = len(bilan.erreurs)
    total_categories = acceptes + doublons + a_verifier + a_valider + ecartes + erreurs
    fichiers_lus = max(int(getattr(bilan, "fichiers_lus", 0) or 0), total_categories)
    return {
        "numero_execution": int(numero),
        "date": (moment or datetime.now().astimezone()).isoformat(timespec="seconds"),
        "fichiers_lus": fichiers_lus,
        "acceptes": acceptes,
        "doublons": doublons,
        "a_verifier": a_verifier,
        "a_valider": a_valider,
        "ecartes": ecartes,
        "erreurs": erreurs,
        "totaux": {
            "ht": round(float(bilan.total_ht), 2),
            "tva": round(float(bilan.total_tva), 2),
            "ttc": round(float(bilan.total_ttc), 2),
        },
        "avertissements": [
            str(avertissement)
            for avertissement in bilan.avertissements
            if str(avertissement).strip()
        ],
        "fichiers": {
            "acceptes": [str(fichier) for fichier in bilan.archives],
            "doublons": [str(fichier) for fichier in bilan.doublons],
            "a_verifier": [str(fichier) for fichier in bilan.a_verifier],
            "a_valider": [str(fichier) for fichier in bilan.a_valider],
            "ecartes": [str(fichier) for fichier in bilan.ecartes],
            "erreurs": [str(fichier) for fichier in bilan.erreurs],
        },
        "arrete": bool(bilan.arrete),
        "erreur": str(erreur or ""),
    }


def _ecrire_json(chemin: Path, rapport: dict[str, Any]) -> None:
    ecriture_atomique.ecrire_texte(
        chemin,
        json.dumps(rapport, ensure_ascii=False, indent=2) + "\n",
    )
    permissions.proteger_chemin(chemin, 0o600)


def ecrire_rapport(
    bilan: Bilan,
    chemins: Chemins,
    moment: datetime | None = None,
    erreur: str = "",
) -> Path:
    """Ecrit le rapport numerote du tri et retourne son chemin."""
    dossier = dossier_rapports(chemins)
    dossier.mkdir(parents=True, exist_ok=True)
    numero = prochain_numero(dossier)
    chemin = dossier / f"execution_{numero:04d}.json"
    _ecrire_json(chemin, construire_rapport(bilan, numero, moment, erreur))
    compteur = dossier / FICHIER_COMPTEUR
    try:
        ecriture_atomique.ecrire_texte(compteur, f"{numero}\n")
        permissions.proteger_chemin(compteur, 0o600)
    except OSError as exc:
        logger.warning("Compteur des rapports non enregistre : %s", exc)
    permissions.proteger_chemin(dossier, 0o700)
    logger.info("Rapport d'execution ecrit : %s", chemin.name)
    return chemin


def actualiser_rapport(bilan: Bilan, chemins: Chemins) -> Path:
    """Reecrit le rapport deja ecrit pour y ajouter les derniers avertissements."""
    chemin_brut = getattr(bilan, "rapport_execution", None)
    chemin = Path(chemin_brut) if chemin_brut is not None else None
    correspondance = (
        _MOTIF_FICHIER.match(chemin.name) if chemin is not None else None
    )
    if chemin is None or correspondance is None:
        chemin = ecrire_rapport(bilan, chemins)
    else:
        chemin.parent.mkdir(parents=True, exist_ok=True)
        numero = int(correspondance.group(1))
        _ecrire_json(chemin, construire_rapport(bilan, numero))
        logger.info("Rapport d'execution actualise : %s", chemin.name)
    bilan.rapport_execution = chemin
    return chemin
