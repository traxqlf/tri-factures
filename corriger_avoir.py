#!/usr/bin/env python3
"""Script volontaire de correction de l'avoir existant.

Par défaut, ce script ne lit que la base et affiche la proposition. Il ne
modifie rien. L'écriture exige toutes les options ci-dessous :

    python corriger_avoir.py --dry-run
    python corriger_avoir.py --appliquer --confirmation JE_CONFIRME \
        --sauvegarde sauvegardes/BOULANGER_ALES_PRE_CORRECTION_DRY_RUN/2026-12-14

La sauvegarde doit avoir été vérifiée et contenir encore la ligne négative.
Cette correction doit être approuvée par l'utilisateur ; elle n'est jamais
lancée automatiquement.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from src.config import Chemins
from src.correction_avoir import CONFIRMATION, appliquer, proposer, reprendre


def _arguments() -> argparse.Namespace:
    analyseur = argparse.ArgumentParser(
        description="Propose ou applique la correction d'un avoir, avec accord explicite."
    )
    analyseur.add_argument("--id", type=int, default=1, help="Identifiant de l'avoir (défaut : 1).")
    analyseur.add_argument(
        "--dry-run",
        action="store_true",
        help="Lecture seule (comportement par défaut).",
    )
    analyseur.add_argument(
        "--appliquer",
        action="store_true",
        help="Écrit la correction. Exige --confirmation et --sauvegarde.",
    )
    analyseur.add_argument(
        "--confirmation",
        default="",
        help=f"Texte exact exigé pour écrire : {CONFIRMATION}",
    )
    analyseur.add_argument(
        "--sauvegarde",
        type=Path,
        help="Dossier de sauvegarde vérifié, antérieur à la correction.",
    )
    return analyseur.parse_args()


def main() -> int:
    arguments = _arguments()
    if arguments.dry_run and arguments.appliquer:
        print("Choisissez soit --dry-run, soit --appliquer.", file=sys.stderr)
        return 2
    chemins = Chemins.par_defaut()
    try:
        # Une correction interrompue doit etre terminee avant toute lecture.
        reprendre(chemins)
        proposition = proposer(chemins, arguments.id)
        print("PROPOSITION DE CORRECTION (LECTURE SEULE)")
        print(f"  {proposition.resume()}")
        if proposition.deja_appliquee:
            print("  Déjà en positif : aucune correction à faire.")
            return 0
        if not arguments.appliquer:
            print("  Aucune écriture. Utilisez --appliquer avec accord et sauvegarde.")
            return 0
        if arguments.sauvegarde is None:
            print("--sauvegarde est obligatoire avec --appliquer.", file=sys.stderr)
            return 2
        appliquer(
            chemins,
            arguments.sauvegarde,
            identifiant=arguments.id,
            confirmation=arguments.confirmation,
        )
        print("Correction appliquée avec l'accord explicite et la sauvegarde fournie.")
        return 0
    except (ValueError, RuntimeError) as exc:
        print(f"Correction refusée : {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
