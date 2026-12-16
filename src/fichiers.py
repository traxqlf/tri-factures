"""Noms de fichiers et chemins d'archive partages par le logiciel.

Les archives peuvent contenir deux formes de chemins :

- un chemin absolu, ecrit par les versions recentes ;
- un chemin relatif a `dossiers_archives.parent`, ecrit par les anciennes
  versions. Il reste lisible pour ne pas casser les 97 factures deja rangees.
"""

from __future__ import annotations

import re
import unicodedata
from pathlib import Path

from src.config import EXT_PDF, RACINE
from src.normalisation import slug_fichier

#: Longueurs maximales des morceaux d'un nom de fichier range. Windows 11
#: refuse les chemins de plus de 260 caracteres.
LONGUEUR_FOURNISSEUR_FICHIER = 40
LONGUEUR_NUMERO_FICHIER = 35
LONGUEUR_DOSSIER_FOURNISSEUR = 60


def nettoyer_segment(texte: str) -> str:
    """Majuscules sans accents, caracteres non surs remplaces par `_`."""
    decompose = unicodedata.normalize("NFKD", str(texte or ""))
    sans_accents = "".join(c for c in decompose if not unicodedata.combining(c))
    nettoye = re.sub(r"[^A-Za-z0-9\-]+", "_", sans_accents.strip()).strip("_-")
    return nettoye.upper() or "INCONNU"


def slug_court(nom: str, maximum: int) -> str:
    """Nom sur pour le disque, borne a `maximum` caracteres."""
    return slug_fichier(nom)[:maximum].strip("_") or "INCONNU"


def nom_archive(date_facture: str, fournisseur_normalise: str, numero_facture: str) -> str:
    """AAAA-MM-JJ_FOURNISSEUR_NUMERO.pdf, sans caractere interdit."""
    fournisseur = slug_court(fournisseur_normalise, LONGUEUR_FOURNISSEUR_FICHIER)
    numero = nettoyer_segment(numero_facture)[:LONGUEUR_NUMERO_FICHIER].strip("_-")
    return f"{date_facture}_{fournisseur}_{numero or 'INCONNU'}{EXT_PDF}"


def chemin_libre(dossier: Path, nom: str) -> Path:
    """Retourne un chemin non utilise dans `dossier` (suffixe __2, __3, ...)."""
    candidat = Path(dossier) / nom
    if not candidat.exists():
        return candidat
    base, suffixe = candidat.stem, candidat.suffix
    index = 2
    while True:
        nouveau = candidat.parent / f"{base}__{index}{suffixe}"
        if not nouveau.exists():
            return nouveau
        index += 1


def resoudre_archive(stocke: str, archives: Path | str) -> Path | None:
    """Retrouve le PDF range a partir du chemin memorise en base.

    Returns:
        Le chemin probable, ou None si `stocke` est vide. Le fichier peut
        manquer : l'appelant verifie `is_file()`.
    """
    texte = str(stocke or "").strip()
    if not texte:
        return None
    chemin = Path(texte).expanduser()
    if chemin.is_absolute():
        return chemin

    racine_archives = Path(archives).expanduser()
    candidats = [racine_archives.parent / chemin, RACINE / chemin]
    for candidat in candidats:
        if candidat.is_file():
            return candidat
    return candidats[0]


def chemin_archive_valide(stocke: str, archives: Path | str) -> Path | None:
    """Chemin d'un PDF range, seulement s'il existe et reste dans les archives."""
    chemin = resoudre_archive(stocke, archives)
    if chemin is None:
        return None
    try:
        chemin = chemin.resolve()
        if not chemin.is_relative_to(Path(archives).expanduser().resolve()):
            return None
    except (OSError, ValueError):
        return None
    return chemin if chemin.is_file() else None
