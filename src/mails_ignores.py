"""Mails avec un PDF non retenu par la recherche automatique.

La liste est gardee dans un petit fichier JSON local, propre a chaque boite.
Elle sert seulement a proposer une recuperation manuelle : les mails ne sont
jamais marques comme lus, deplaces ou modifies dans la boite.
"""

from __future__ import annotations

import hashlib
import json
import logging
import os
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

logger = logging.getLogger(__name__)

#: Nombre maximal de mails gardes dans la liste (les plus recents).
MAX_ENTREES = 100

#: Champs montres a l'interface. Les identifiants internes restent masques.
CHAMPS_PUBLICS = (
    "cle",
    "boite",
    "fournisseur",
    "objet",
    "expediteur",
    "date",
    "pieces",
    "raison",
)


def cle_mail(fournisseur: str, identifiant: str) -> str:
    """Cle stable et opaque d'un mail, pour ne pas exposer son identifiant."""
    brut = f"{fournisseur}\0{identifiant}".encode("utf-8")
    return hashlib.sha256(brut).hexdigest()[:24]


def _texte(valeur: Any) -> str:
    return " ".join(str(valeur or "").split())


def _entree_propre(brut: Any) -> dict[str, Any] | None:
    if not isinstance(brut, dict):
        return None
    cle = _texte(brut.get("cle"))
    fournisseur = _texte(brut.get("fournisseur"))
    message_id = _texte(brut.get("message_id"))
    if not cle or not fournisseur or not message_id:
        return None
    pieces_brutes = brut.get("pieces")
    pieces = (
        [_texte(piece) for piece in pieces_brutes if _texte(piece)]
        if isinstance(pieces_brutes, list)
        else []
    )
    return {
        "cle": cle,
        "fournisseur": fournisseur,
        "message_id": message_id,
        "uid": _texte(brut.get("uid")),
        "boite": _texte(brut.get("boite")),
        "objet": _texte(brut.get("objet")),
        "expediteur": _texte(brut.get("expediteur")),
        "date": _texte(brut.get("date")),
        "pieces": pieces,
        "raison": _texte(brut.get("raison")),
        "detecte": _texte(brut.get("detecte")),
    }


def _trier(entrees: list[dict[str, Any]]) -> list[dict[str, Any]]:
    return sorted(
        entrees,
        key=lambda entree: (entree.get("date", ""), entree.get("detecte", "")),
        reverse=True,
    )


def charger(chemin: Path) -> list[dict[str, Any]]:
    """Lit la liste ; un fichier absent ou abime donne une liste vide."""
    try:
        with Path(chemin).open("r", encoding="utf-8") as flux:
            contenu = json.load(flux)
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return []
    if not isinstance(contenu, list):
        return []
    entrees: list[dict[str, Any]] = []
    for brut in contenu:
        entree = _entree_propre(brut)
        if entree is not None:
            entrees.append(entree)
    return _trier(entrees)[:MAX_ENTREES]


def enregistrer(chemin: Path, entrees: list[dict[str, Any]]) -> bool:
    """Ecrit la liste en deux temps et protege le fichier (0600).

    Returns:
        Vrai seulement si le fichier a vraiment ete remplace.
    """
    cible = Path(chemin)
    provisoire = cible.with_name(cible.name + ".tmp")
    try:
        cible.parent.mkdir(parents=True, exist_ok=True)
        with provisoire.open("w", encoding="utf-8") as flux:
            json.dump(_trier(entrees)[:MAX_ENTREES], flux, ensure_ascii=False, indent=2)
        try:
            os.chmod(provisoire, 0o600)
        except OSError:  # systemes sans droits POSIX
            pass
        os.replace(provisoire, cible)
        return True
    except OSError:
        logger.warning(
            "Impossible d'enregistrer les mails avec PDF non retenus dans %s",
            cible,
            exc_info=True,
        )
        try:
            provisoire.unlink(missing_ok=True)
        except OSError:
            pass
        return False


def ajouter(chemin: Path, entree: dict[str, Any]) -> dict[str, Any] | None:
    """Ajoute ou remplace un mail dans la liste, puis enregistre.

    Returns:
        L'entree enregistree, ou None si l'ecriture a echoue.
    """
    propre = _entree_propre(entree)
    if propre is None:
        return None
    if not propre["detecte"]:
        propre["detecte"] = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    entrees = [item for item in charger(chemin) if item["cle"] != propre["cle"]]
    entrees.append(propre)
    if not enregistrer(chemin, entrees):
        return None
    return propre


def retirer(chemin: Path, cle: str) -> bool:
    """Retire un mail de la liste ; vrai seulement si le retrait est enregistre."""
    entrees = charger(chemin)
    restantes = [item for item in entrees if item["cle"] != str(cle)]
    if len(restantes) == len(entrees):
        return False
    return enregistrer(chemin, restantes)


def trouver(chemin: Path, cle: str) -> dict[str, Any] | None:
    for entree in charger(chemin):
        if entree["cle"] == str(cle):
            return entree
    return None


def lister(chemin: Path) -> list[dict[str, Any]]:
    return charger(chemin)


def public(entree: dict[str, Any]) -> dict[str, Any]:
    """Copie sans identifiant interne, prete pour l'interface."""
    resultat = {champ: entree.get(champ, "") for champ in CHAMPS_PUBLICS}
    resultat["pieces"] = list(entree.get("pieces") or [])
    return resultat


def lister_public(chemin: Path) -> list[dict[str, Any]]:
    return [public(entree) for entree in lister(chemin)]
