"""Reperer deux factures qui se ressemblent presque, sans rien supprimer.

La base bloque deja les vrais doublons : meme fichier (empreinte du PDF) ou
meme numero chez le meme fournisseur. Restent les cas « presque pareils » :

- le fournisseur a renvoye la facture avec un numero legerement different
  (« F5230369115 » puis « F5230369115002 ») ;
- deux factures du meme fournisseur, du meme montant, a quelques jours
  d'ecart, portent deux numeros differents.

Ces cas ne sont **pas** des doublons certains : deux achats identiques peuvent
arriver la meme semaine. Le logiciel ne supprime donc jamais rien tout seul :
il montre la paire, et l'utilisateur decide. Un bouton range la paire dans
`config/doublons_ecartes.json` pour ne plus la revoir.
"""

from __future__ import annotations

import json
import logging
import re
from datetime import date
from typing import Any

from src.config import CONFIG_DIR, Chemins
from src.database import BaseFactures

logger = logging.getLogger(__name__)

#: Fichier des paires deja regardees par l'utilisateur.
FICHIER_ECARTES = CONFIG_DIR / "doublons_ecartes.json"

#: Ecart de montant tolere (arrondi d'un centime ou deux).
ECART_MONTANT_MAXIMUM = 0.02

#: Deux factures du meme montant a plus de trois semaines d'ecart : ce n'est
#: plus une facture renvoyee, c'est une commande qui se repete.
ECART_JOURS_MEME_MONTANT = 20

#: Deux numeros presque identiques peuvent arriver un peu plus tard.
ECART_JOURS_NUMERO_PROCHE = 60

#: En dessous, un numero est trop court pour dire qu'il ressemble a un autre.
LONGUEUR_NUMERO_MINIMUM = 6

MOTIFS = {
    "numero_proche": "Numéros presque identiques",
    "meme_montant": "Même fournisseur, même montant, dates proches",
}


# ---------------------------------------------------------------------------
# Paires deja regardees
# ---------------------------------------------------------------------------
def _lire_ecartes() -> set[str]:
    try:
        with FICHIER_ECARTES.open("r", encoding="utf-8") as flux:
            donnees = json.load(flux)
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return set()
    if not isinstance(donnees, list):
        return set()
    return {str(cle) for cle in donnees}


def ecarter(cle: str) -> None:
    """Note que l'utilisateur a regarde cette paire et l'a jugee normale."""
    propre = str(cle or "").strip()
    if not propre:
        return
    cles = _lire_ecartes()
    if propre in cles:
        return
    cles.add(propre)
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    provisoire = FICHIER_ECARTES.with_suffix(".json.tmp")
    try:
        provisoire.write_text(
            json.dumps(sorted(cles), ensure_ascii=False, indent=2), encoding="utf-8"
        )
        provisoire.replace(FICHIER_ECARTES)
    except OSError:
        logger.exception("Paire de doublons impossible a memoriser")
        return
    logger.info("Paire de factures ecartee : %s", propre)


def reinitialiser() -> None:
    """Oublie toutes les paires ecartees (utile pour les tests)."""
    try:
        FICHIER_ECARTES.unlink()
    except FileNotFoundError:
        pass
    except OSError:
        logger.debug("Fichier des doublons ecartes non supprimable", exc_info=True)


# ---------------------------------------------------------------------------
# Rapprochement
# ---------------------------------------------------------------------------
def _numero_reduit(numero: str) -> str:
    """« F5230369115 002 » donne « f5230369115002 »."""
    return re.sub(r"[^0-9a-z]", "", str(numero or "").lower())


def _numeros_proches(un: str, autre: str) -> bool:
    """Vrai si l'un des numeros est le debut de l'autre (numero complete)."""
    a, b = _numero_reduit(un), _numero_reduit(autre)
    if not a or not b or a == b:
        return False
    court, long_ = (a, b) if len(a) <= len(b) else (b, a)
    if len(court) < LONGUEUR_NUMERO_MINIMUM:
        return False
    return long_.startswith(court)


def _jours(date_iso: str) -> date | None:
    try:
        return date.fromisoformat(str(date_iso))
    except (TypeError, ValueError):
        return None


def _cle_paire(un: Any, autre: Any) -> str:
    """Cle stable, quel que soit l'ordre des deux factures."""
    petit, grand = sorted((int(un.id), int(autre.id)))
    return f"{petit}|{grand}"


def _resume(facture: Any) -> dict[str, Any]:
    return {
        "id": int(facture.id),
        "numero": facture.numero_facture,
        "date": facture.date_facture,
        "montant": round(float(facture.montant_ttc), 2),
    }


def analyser(chemins: Chemins) -> dict[str, Any]:
    """Paires de factures qui se ressemblent. Ne leve jamais d'exception."""
    vide: dict[str, Any] = {"total": 0, "paires": []}
    try:
        base = BaseFactures(chemins.base_db)
        factures = base.toutes_les_factures()
    except Exception:
        logger.debug("Analyse des doublons proches impossible", exc_info=True)
        return vide
    if len(factures) < 2:
        return vide

    groupes: dict[str, list[Any]] = {}
    for facture in factures:
        groupes.setdefault(facture.fournisseur_normalise, []).append(facture)

    ecartes = _lire_ecartes()
    paires: list[dict[str, Any]] = []

    for groupe in groupes.values():
        if len(groupe) < 2:
            continue
        for index, premier in enumerate(groupe):
            for second in groupe[index + 1 :]:
                if premier.type != second.type:
                    # Une facture et un avoir du meme montant sont normaux.
                    continue
                jour_un, jour_deux = _jours(premier.date_facture), _jours(second.date_facture)
                if jour_un is None or jour_deux is None:
                    continue
                ecart_jours = abs((jour_un - jour_deux).days)

                motif = ""
                if _numeros_proches(
                    premier.numero_facture, second.numero_facture
                ) and ecart_jours <= ECART_JOURS_NUMERO_PROCHE:
                    motif = "numero_proche"
                elif (
                    abs(float(premier.montant_ttc) - float(second.montant_ttc))
                    <= ECART_MONTANT_MAXIMUM
                    and ecart_jours <= ECART_JOURS_MEME_MONTANT
                ):
                    motif = "meme_montant"
                if not motif:
                    continue

                cle = _cle_paire(premier, second)
                if cle in ecartes:
                    continue
                paires.append(
                    {
                        "cle": cle,
                        "motif": motif,
                        "explication": MOTIFS[motif],
                        "fournisseur": premier.fournisseur or "Fournisseur",
                        "ecart_jours": ecart_jours,
                        "a": _resume(premier),
                        "b": _resume(second),
                    }
                )

    paires.sort(
        key=lambda paire: (paire["a"]["date"], paire["b"]["date"]), reverse=True
    )
    if paires:
        logger.debug(
            "Factures qui se ressemblent : %s",
            ", ".join(
                f"{paire['fournisseur']} ({paire['motif']})" for paire in paires
            ),
        )
    return {"total": len(paires), "paires": paires}
