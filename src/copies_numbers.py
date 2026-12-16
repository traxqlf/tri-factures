"""Copies Numbers des deux classeurs Excel (Mac uniquement).

L'interface et le tri automatique appellent la meme fonction : les fichiers
`.numbers` restent ainsi a jour, que le tri ait ete lance a la main ou par le
systeme a l'heure choisie.
"""

from __future__ import annotations

import logging
import os
import subprocess
import sys

from src.config import Chemins

logger = logging.getLogger(__name__)


def _numbers_ouvert() -> bool:
    """Vrai si Numbers tourne deja sur le Mac.

    Sans cette verification, chaque tri declenchait un aller-retour AppleScript
    qui echouait bruyamment quand Numbers etait ferme, alors que les classeurs
    Excel, eux, etaient bien ecrits.
    """
    try:
        return subprocess.run(
            ["pgrep", "-x", "Numbers"], capture_output=True, timeout=10
        ).returncode == 0
    except Exception:  # pragma: no cover - defensive
        return True


def exporter(chemins: Chemins) -> None:
    """Recopie les deux classeurs Excel en fichiers Numbers."""
    if sys.platform != "darwin":
        return
    if not _numbers_ouvert():
        logger.debug("Numbers n'est pas ouvert : copies .numbers laissees telles quelles.")
        return
    for classeur in (chemins.suivi_xlsx, chemins.tva_xlsx):
        if not classeur.exists():
            continue
        cible = classeur.with_suffix(".numbers")
        temporaire = cible.with_name(f"~{cible.name}")
        script = (
            'tell application "Numbers"\n'
            f'  set d to open (POSIX file "{classeur}")\n'
            "  delay 2\n"
            f"  save d in (POSIX file \"{temporaire}\")\n"
            "  close d saving no\n"
            "end tell"
        )
        try:
            resultat = subprocess.run(
                ["osascript", "-e", script], capture_output=True, text=True, timeout=180
            )
            if resultat.returncode != 0 or not temporaire.exists():
                logger.warning(
                    "Copie Numbers impossible pour %s : %s",
                    classeur.name,
                    (resultat.stderr or "").strip()[:160],
                )
                continue
            os.replace(temporaire, cible)
            logger.info("Copie Numbers a jour : %s", cible.name)
        except Exception:
            logger.exception("Copie Numbers impossible pour %s", classeur.name)
            temporaire.unlink(missing_ok=True)
