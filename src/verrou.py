"""Verrou d'exploitation : un seul traitement a la fois.

Le tri depuis la fenetre, le tri planifie, la recherche dans les boites, les
corrections, la sauvegarde et la remise a zero partagent le meme verrou. Le
second traitement est refuse proprement au lieu d'ecrire au meme moment.
"""

from __future__ import annotations

import os
import socket
import time
from pathlib import Path

from src.config import DATA_DIR


class VerrouOccupe(RuntimeError):
    """Un autre traitement utilise deja le verrou."""


class Verrou:
    """Verrou de fichier compatible macOS, Linux et Windows."""

    def __init__(self, nom: str = "operations", chemin: Path | str | None = None) -> None:
        self.chemin = Path(chemin) if chemin else DATA_DIR / f".{nom}.lock"
        self._descripteur: int | None = None

    def acquerir(self, attente: float = 0.0) -> "Verrou":
        """Prend le verrou. Avec `attente`, reessaie pendant ce nombre de secondes."""
        self.chemin.parent.mkdir(parents=True, exist_ok=True)
        descripteur = os.open(self.chemin, os.O_RDWR | os.O_CREAT, 0o600)
        if os.name == "nt" and os.fstat(descripteur).st_size == 0:
            os.write(descripteur, b"\0")
            os.fsync(descripteur)

        limite = time.monotonic() + max(0.0, float(attente))
        while True:
            try:
                if os.name == "nt":
                    import msvcrt

                    os.lseek(descripteur, 0, os.SEEK_SET)
                    msvcrt.locking(descripteur, msvcrt.LK_NBLCK, 1)  # type: ignore[attr-defined]
                else:
                    import fcntl

                    fcntl.flock(descripteur, fcntl.LOCK_EX | fcntl.LOCK_NB)
                break
            except OSError as exc:
                if time.monotonic() >= limite:
                    os.close(descripteur)
                    raise VerrouOccupe(
                        "Un autre traitement est deja en cours. "
                        "Attendez qu'il se termine, puis reessayez."
                    ) from exc
                time.sleep(0.1)

        self._descripteur = descripteur
        try:
            os.ftruncate(descripteur, 0)
            information = (
                f"pid={os.getpid()} host={socket.gethostname()} "
                f"debut={time.strftime('%Y-%m-%d %H:%M:%S')}\n"
            )
            os.write(descripteur, information.encode("utf-8"))
            os.fsync(descripteur)
        except OSError:
            pass
        return self

    def relacher(self) -> None:
        """Rend le verrou. Sans verrou pris, ne fait rien."""
        if self._descripteur is None:
            return
        descripteur = self._descripteur
        self._descripteur = None
        try:
            if os.name == "nt":
                import msvcrt

                os.lseek(descripteur, 0, os.SEEK_SET)
                msvcrt.locking(descripteur, msvcrt.LK_UNLCK, 1)  # type: ignore[attr-defined]
            else:
                import fcntl

                fcntl.flock(descripteur, fcntl.LOCK_UN)
        except OSError:
            pass
        finally:
            os.close(descripteur)

    def __enter__(self) -> "Verrou":
        return self.acquerir()

    def __exit__(self, exc_type: object, exc: object, trace: object) -> None:
        self.relacher()
