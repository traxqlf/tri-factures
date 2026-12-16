#!/usr/bin/env python3
"""Restaure une sauvegarde chiffree dans un dossier de reprise.

La restauration commence toujours dans un dossier separe. Elle ne remplace
jamais les donnees de l'application sans l'option ``--ecraser``.

Exemple :

    python restaurer_sauvegarde.py \
      --sauvegarde sauvegardes/2026-12-14 \
      --destination /tmp/reprise-factures \
      --confirmation RESTAURER
"""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path

from src import sauvegarde


def main(argv: list[str] | None = None) -> int:
    parseur = argparse.ArgumentParser(description=__doc__)
    parseur.add_argument(
        "--sauvegarde",
        required=True,
        type=Path,
        help="Dossier de sauvegarde qui contient MANIFESTE.json.",
    )
    parseur.add_argument(
        "--destination",
        required=True,
        type=Path,
        help="Dossier vide où reconstruire les fichiers (data/, config/, ...).",
    )
    parseur.add_argument(
        "--confirmation",
        required=True,
        help="Écrivez RESTAURER pour confirmer l'opération.",
    )
    parseur.add_argument(
        "--ecraser",
        action="store_true",
        help="Remplace les fichiers déjà présents dans la destination.",
    )
    arguments = parseur.parse_args(argv)

    if arguments.confirmation != "RESTAURER":
        print("Restauration refusée : --confirmation doit valoir RESTAURER.")
        return 2

    logging.basicConfig(level=logging.INFO, format="%(message)s")
    try:
        resultat = sauvegarde.restaurer(
            arguments.sauvegarde,
            arguments.destination,
            ecraser=bool(arguments.ecraser),
        )
    except (OSError, ValueError, RuntimeError) as exc:
        print(f"Restauration impossible : {exc}")
        return 1

    print(
        f"Restauration terminée : {resultat['fichiers']} fichier(s), "
        f"base vérifiée dans {resultat['base']}."
    )
    print("Contrôlez le dossier, puis remplacez les données de l'application.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
