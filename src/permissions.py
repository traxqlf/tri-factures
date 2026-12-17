"""Permissions des fichiers sensibles : secrets et donnees comptables.

Sur macOS et Linux, les fichiers passent en 600 (proprietaire seulement) et
les dossiers du logiciel en 700. Sur Windows, `os.chmod` ne gere que le bit
lecture seule : la protection forte reste le compte Windows et BitLocker.
"""

from __future__ import annotations

import logging
import os
from pathlib import Path

from src.config import CONFIG_DIR, DATA_DIR, LOG_DIR, RACINE, SAUVEGARDES_DIR, Chemins

logger = logging.getLogger(__name__)


def proteger_chemin(chemin: Path | str, mode: int) -> None:
    """Applique un mode POSIX, sans jamais faire echouer le logiciel."""
    cible = Path(chemin)
    if not cible.exists():
        return
    try:
        os.chmod(cible, mode)
    except OSError as exc:
        logger.debug("Permissions non modifiables pour %s : %s", cible, exc)


def proteger_arbre(dossier: Path | str) -> None:
    """Protege un dossier et tout son contenu (sauvegarde avant remise a zero)."""
    racine = Path(dossier)
    if not racine.is_dir():
        return
    proteger_chemin(racine, 0o700)
    for element in racine.rglob("*"):
        if element.is_dir():
            proteger_chemin(element, 0o700)
        elif element.is_file():
            proteger_chemin(element, 0o600)


def proteger_fichiers(chemins: Chemins) -> None:
    """Protege les secrets et les fichiers comptables du dossier courant."""
    for dossier in (CONFIG_DIR, DATA_DIR, LOG_DIR, SAUVEGARDES_DIR):
        if Path(dossier).is_dir():
            proteger_chemin(dossier, 0o700)

    fichiers = [
        RACINE / ".env",
        CONFIG_DIR / "app_settings.json",
        CONFIG_DIR / "cle_sauvegarde.bin",
        DATA_DIR / "outlook_token.json",
        DATA_DIR / "gmail_vus.json",
        DATA_DIR / "outlook_vus.json",
        DATA_DIR / "gmail_mails_ignores.json",
        DATA_DIR / "gmail_mails_ignores_curseurs.json",
        DATA_DIR / "outlook_mails_ignores.json",
        Path(chemins.base_db),
        Path(chemins.suivi_xlsx),
        Path(chemins.tva_xlsx),
        RACINE / "RAPPORT_MIGRATION.txt",
    ]
    for fichier in fichiers:
        if Path(fichier).is_file():
            proteger_chemin(fichier, 0o600)

    for fichier in CONFIG_DIR.glob("*.json"):
        if fichier.is_file():
            proteger_chemin(fichier, 0o600)
    for motif in ("*.db", "*.db-*", "*.xlsx", ".operations.lock"):
        for fichier in DATA_DIR.glob(motif):
            if fichier.is_file():
                proteger_chemin(fichier, 0o600)
    for journal in LOG_DIR.glob("*"):
        if journal.is_file():
            proteger_chemin(journal, 0o600)

    comptable = Path(chemins.comptable)
    for nom in (
        "ecritures_fec.txt",
        "ecritures.csv",
        "suivi_factures.xlsx",
        "calcul_tva.xlsx",
        "LISEZ-MOI.txt",
    ):
        proteger_chemin(comptable / nom, 0o600)
