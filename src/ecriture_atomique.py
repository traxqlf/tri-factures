"""Ecrire un fichier en une seule fois : ancien fichier ou nouveau, jamais coupe.

Le fichier est d'abord ecrit dans un fichier temporaire du meme dossier, puis
remplace le fichier final par `os.replace`. Si l'ecriture echoue, l'ancien
fichier reste intact et le temporaire est supprime.
"""

from __future__ import annotations

import os
import shutil
import tempfile
from contextlib import contextmanager
from pathlib import Path
from typing import Iterator


@contextmanager
def fichier_temporaire(destination: Path | str) -> Iterator[Path]:
    """Donne un chemin temporaire dans le dossier de `destination`.

    Le temporaire est supprime si le bloc leve une exception. L'appelant doit
    appeler `os.replace` (ou `remplacer`) pour le renommer en fichier final.
    """
    destination = Path(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    descripteur, nom = tempfile.mkstemp(
        prefix=f".{destination.name}.", suffix=".tmp", dir=destination.parent
    )
    os.close(descripteur)
    temporaire = Path(nom)
    try:
        yield temporaire
    except BaseException:
        temporaire.unlink(missing_ok=True)
        raise


def remplacer(temporaire: Path | str, destination: Path | str) -> Path:
    """Remplace le fichier final par le temporaire, sans laisser de moitie."""
    temporaire = Path(temporaire)
    destination = Path(destination)
    try:
        os.replace(temporaire, destination)
    except BaseException:
        temporaire.unlink(missing_ok=True)
        raise
    return destination


def ecrire_texte(
    destination: Path | str,
    contenu: str,
    *,
    encoding: str = "utf-8",
    newline: str | None = None,
) -> Path:
    """Ecrit un texte complet, puis remplace l'ancien fichier."""
    destination = Path(destination)
    with fichier_temporaire(destination) as temporaire:
        with temporaire.open("w", encoding=encoding, newline=newline) as flux:
            flux.write(contenu)
            flux.flush()
            os.fsync(flux.fileno())
        remplacer(temporaire, destination)
    return destination


def copier_fichier(source: Path | str, destination: Path | str) -> Path:
    """Copie un fichier vers un temporaire, puis remplace la destination."""
    source = Path(source)
    destination = Path(destination)
    with fichier_temporaire(destination) as temporaire:
        shutil.copy2(source, temporaire)
        remplacer(temporaire, destination)
    return destination
