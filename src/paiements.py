"""Suivi des paiements : factures echues non payees.

Une facture est « en retard » quand elle est de type FACTURE, qu'aucune date de
paiement n'est enregistree et que sa date d'echeance est anterieure à aujourd'hui.
"""

from __future__ import annotations

import logging
from datetime import date
from pathlib import Path
from typing import Any

from src import fichiers
from src.config import Chemins
from src.database import BaseFactures, FactureEnBase

logger = logging.getLogger(__name__)


def est_en_retard(facture: FactureEnBase, aujourd_hui: date | None = None) -> bool:
    """Vrai si la facture est echue et n'est pas marquee payee."""
    if str(facture.type or "").strip().upper() == "AVOIR":
        return False
    if str(facture.date_paiement or "").strip():
        return False
    echeance = str(facture.date_echeance or "").strip()
    if not echeance:
        return False
    reference = aujourd_hui or date.today()
    return echeance < reference.isoformat()


def jours_retard(facture: FactureEnBase, aujourd_hui: date | None = None) -> int:
    """Nombre de jours entiers entre l'echeance et aujourd'hui (0 si non echue)."""
    if not est_en_retard(facture, aujourd_hui):
        return 0
    reference = aujourd_hui or date.today()
    try:
        echeance = date.fromisoformat(str(facture.date_echeance))
    except ValueError:
        return 0
    return max((reference - echeance).days, 0)


def statut(facture: FactureEnBase, aujourd_hui: date | None = None) -> str:
    """Statut affichable : avoir, payee, en_retard ou a_payer."""
    if str(facture.type or "").strip().upper() == "AVOIR":
        return "avoir"
    if str(facture.date_paiement or "").strip():
        return "payee"
    if est_en_retard(facture, aujourd_hui):
        return "en_retard"
    return "a_payer"


def analyser(chemins: Chemins, aujourd_hui: date | None = None) -> dict[str, Any]:
    """Resume les factures echues non payees, de la plus ancienne a la plus recente."""
    reference = aujourd_hui or date.today()
    try:
        factures = BaseFactures(chemins.base_db).toutes_les_factures()
    except Exception:
        logger.warning("Lecture des factures impossible pour le suivi des paiements", exc_info=True)
        return {"total": 0, "montant_total": 0.0, "factures": []}

    archives = Path(chemins.archives)
    retenues: list[dict[str, Any]] = []
    for facture in factures:
        if not est_en_retard(facture, reference):
            continue
        retenues.append(
            {
                "id": int(facture.id),
                "fournisseur": str(facture.fournisseur or ""),
                "numero": str(facture.numero_facture or ""),
                "date": str(facture.date_facture or ""),
                "date_echeance": str(facture.date_echeance or ""),
                "jours_retard": jours_retard(facture, reference),
                "montant": round(float(facture.montant_ttc), 2),
                "a_pdf": fichiers.chemin_archive_valide(
                    str(facture.fichier_archive or ""), archives
                )
                is not None,
            }
        )
    retenues.sort(key=lambda ligne: (ligne["date_echeance"], ligne["fournisseur"], ligne["id"]))
    return {
        "total": len(retenues),
        "montant_total": round(sum(ligne["montant"] for ligne in retenues), 2),
        "factures": retenues,
    }
