#!/usr/bin/env python3
"""Tri automatique quotidien, lance par le systeme a l'heure choisie (macOS ou Windows).

Ce programme fait exactement ce que fait le bouton « Lancer le tri », mais sans
ouvrir de fenetre : il lit les boites laissees actives, range les nouvelles
factures, met a jour les tableaux Excel et le dossier du comptable, puis depose
un compte rendu que l'interface affichera.

Il n'est jamais lance a la main : c'est le systeme qui l'appelle, une fois par
jour, apres l'activation du tri automatique dans l'application.
"""

from __future__ import annotations

import logging
import sys

import main as pipeline
from src import copies_numbers, planificateur, rapports, sauvegarde, securite_logs
from src.config import LOG_DIR, charger_env
from src.settings import Reglages

logger = logging.getLogger("tri_auto")


def configurer_journalisation() -> None:
    """Journal dans logs/tri_auto.log (et a l'ecran si lance depuis un terminal)."""
    # Sous Windows, pythonw.exe ne donne aucun terminal : sys.stdout vaut None.
    securite_logs.configurer_journalisation(
        LOG_DIR / "tri_auto.log",
        max_bytes=2 * 1024 * 1024,
        console=sys.stdout is not None and sys.stdout.isatty(),
    )


def executer() -> int:
    """Execute le pipeline avec les reglages de l'application."""
    configurer_journalisation()
    charger_env()
    reglages = Reglages()
    logger.info("=== Tri automatique quotidien ===")

    try:
        bilan = pipeline.executer(
            avec_gmail=reglages.boite_active("gmail"),
            avec_outlook=reglages.boite_active("outlook"),
            avec_ia=True,
            chemins=reglages.chemins(),
            fournisseur_ia=str(reglages.get("fournisseur_ia", "gemini")),
            cle_api=reglages.cle_pour(),
            depuis=reglages.recherche_depuis(),
        )
    except Exception as exc:  # le compte rendu doit rester lisible
        logger.exception("Tri automatique interrompu : %s", exc)
        planificateur.noter_echec(str(exc))
        return 1

    # Le tri a rendu sa reponse ; la copie externe de fond doit finir avant
    # que ce processus ne se ferme. Son echec reste visible au prochain
    # demarrage, avec le compte rendu du tri.
    echec_copie = False
    for resultat in sauvegarde.attendre_copies():
        if not resultat.get("ok"):
            echec_copie = True
            bilan.avertissements.append(
                str(resultat.get("message") or "La copie externe a échoué.")
            )

    # Memes copies Numbers que le tri lance a la main.
    copies_numbers.exporter(reglages.chemins())
    # Les echecs de copie externe sont des avertissements du tri : le rapport
    # JSON ecrit par le pipeline est complete avant le compte rendu final.
    if not bilan.simulation:
        try:
            rapports.actualiser_rapport(bilan, reglages.chemins())
        except Exception:
            logger.exception("Rapport d'execution non actualise apres la copie externe")
            bilan.avertissements.append(
                "Le rapport d'exécution n'a pas pu être mis à jour après la copie externe."
            )

    planificateur.noter_resultat(bilan)
    planificateur.notifier_resultat(bilan)
    logger.info("=== Tri automatique termine : %s ===", bilan.resume())
    return 2 if bilan.erreurs or echec_copie else 0


if __name__ == "__main__":
    raise SystemExit(executer())
