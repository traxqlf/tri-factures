#!/usr/bin/env python3
"""Point d'entree du tri quotidien des factures.

La logique metier est dans ``src.pipeline``. Ce fichier reste le point
d'entree compatible pour la ligne de commande et pour les appels existants.
"""

from __future__ import annotations

from src import pipeline as _pipeline
from src.pipeline import main

# Compatibilite : les tests et l'interface utilisent les anciens noms
# exposes par `main` (Evenement, Bilan, executer, traiter_pdf, etc.).
for _nom in dir(_pipeline):
    if not _nom.startswith("__"):
        globals()[_nom] = getattr(_pipeline, _nom)

del _nom

if __name__ == "__main__":
    raise SystemExit(main())
