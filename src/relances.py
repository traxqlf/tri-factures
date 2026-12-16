"""Reperer les factures qui manquent peut-etre, sans jamais relancer personne.

Le principe est volontairement prudent :

- seuls les fournisseurs **reguliers** sont surveilles (au moins six factures,
  des delais entre factures qui se ressemblent) ;
- l'alerte n'arrive que **bien apres** le delai habituel, jamais au premier
  jour de retard ;
- un fournisseur qui commande rarement, ou de facon irreguliere, n'est jamais
  signale : chez lui, un trou dans les factures est normal ;
- le logiciel ne contacte **aucun fournisseur** : il affiche une petite liste
  de choses a verifier, a faire quand l'utilisateur le souhaite ;
- un bouton « J'ai verifie » range le fournisseur dans
  `config/relances_ecartees.json` jusqu'a sa prochaine facture.
"""

from __future__ import annotations

import json
import logging
from datetime import date
from statistics import median
from typing import Any

from src.config import CONFIG_DIR, Chemins
from src.database import BaseFactures

logger = logging.getLogger(__name__)

#: Fichier des fournisseurs deja verifies par l'utilisateur.
FICHIER_ECARTES = CONFIG_DIR / "relances_ecartees.json"

#: En dessous de ce nombre de factures, on ne connait pas le rythme.
FACTURES_MINIMUM = 6

#: Ecart median tolere, en proportion du delai habituel : au-dela, le rythme
#: est juge trop irregulier pour qu'un trou veuille dire quelque chose.
#: La mediane des ecarts est tres peu sensible a une commande exceptionnelle.
ECART_MEDIAN_MAXIMUM = 0.5

#: Il faut depasser le delai habituel de ce multiple pour signaler un oubli.
RATIO_RETARD = 2.2

#: Et au moins de ce nombre de jours en plus.
MARGE_JOURS = 45

#: Un achat quasi quotidien n'a pas de rythme mensuel a surveiller.
RYTHME_MINIMUM_JOURS = 7

#: Au-dela, ce n'est plus une facture oubliee : le fournisseur n'est plus utilise.
RETARD_MAXIMUM_JOURS = 365


# ---------------------------------------------------------------------------
# Fournisseurs deja verifies
# ---------------------------------------------------------------------------
def _lire_ecartes() -> dict[str, str]:
    """{fournisseur: date de la derniere facture au moment du « J'ai verifie »}."""
    try:
        with FICHIER_ECARTES.open("r", encoding="utf-8") as flux:
            donnees = json.load(flux)
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return {}
    if not isinstance(donnees, dict):
        return {}
    return {str(cle): str(valeur) for cle, valeur in donnees.items()}


def ecarter(fournisseur_normalise: str, derniere_facture: str) -> None:
    """Note que l'utilisateur a verifie ce fournisseur pour cette facture-la."""
    cle = str(fournisseur_normalise or "").strip()
    if not cle:
        return
    donnees = _lire_ecartes()
    donnees[cle] = str(derniere_facture or "")
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    provisoire = FICHIER_ECARTES.with_suffix(".json.tmp")
    try:
        provisoire.write_text(
            json.dumps(donnees, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        provisoire.replace(FICHIER_ECARTES)
    except OSError:
        logger.exception("Verification de relance impossible a memoriser")
        return
    logger.info("Relance ecartee : %s (derniere facture %s)", cle, derniere_facture)


def reinitialiser() -> None:
    """Oublie toutes les verifications (utile pour les tests)."""
    try:
        FICHIER_ECARTES.unlink()
    except FileNotFoundError:
        pass
    except OSError:
        logger.debug("Fichier des relances ecartees non supprimable", exc_info=True)


# ---------------------------------------------------------------------------
# Analyse du rythme de chaque fournisseur
# ---------------------------------------------------------------------------
def _dates_factures(factures: list[Any]) -> list[date]:
    """Dates des vraies factures (un avoir ne relance pas la cadence)."""
    jours: set[date] = set()
    for facture in factures:
        if facture.type != "FACTURE":
            continue
        try:
            jours.add(date.fromisoformat(str(facture.date_facture)))
        except ValueError:
            continue
    return sorted(jours)


def _mediane(valeurs: list[int] | list[float]) -> float:
    return float(median(valeurs))


def analyser(chemins: Chemins, aujourd_hui: date | None = None) -> dict[str, Any]:
    """Liste des fournisseurs pour lesquels une facture semble manquer.

    Ne leve jamais d'exception : en cas de probleme, la liste est vide.
    """
    aujourd = aujourd_hui or date.today()
    vide: dict[str, Any] = {"total": 0, "fournisseurs": []}
    try:
        base = BaseFactures(chemins.base_db)
        factures = base.toutes_les_factures()
    except Exception:
        logger.debug("Analyse des relances impossible", exc_info=True)
        return vide
    if not factures:
        return vide

    groupes: dict[str, list[Any]] = {}
    for facture in factures:
        groupes.setdefault(facture.fournisseur_normalise, []).append(facture)

    ecartes = _lire_ecartes()
    signaux: list[dict[str, Any]] = []

    for cle, groupe in groupes.items():
        jours = _dates_factures(groupe)
        if len(jours) < FACTURES_MINIMUM:
            continue

        intervalles = [
            (apres - avant).days for avant, apres in zip(jours, jours[1:]) if apres > avant
        ]
        if len(intervalles) < FACTURES_MINIMUM - 1:
            continue

        rythme = _mediane(intervalles)
        if rythme < RYTHME_MINIMUM_JOURS:
            continue
        ecart_median = _mediane([float(abs(valeur - rythme)) for valeur in intervalles])
        if ecart_median > ECART_MEDIAN_MAXIMUM * rythme:
            # Delais trop variables d'une fois sur l'autre : chez ce fournisseur,
            # un trou dans les factures est normal, on ne signale rien.
            continue

        derniere = jours[-1]
        retard = (aujourd - derniere).days
        seuil = max(round(RATIO_RETARD * rythme), round(rythme) + MARGE_JOURS)
        if retard <= seuil or retard > RETARD_MAXIMUM_JOURS:
            continue
        if ecartes.get(cle) == derniere.isoformat():
            # L'utilisateur a deja regarde pour cette meme derniere facture.
            continue

        prochaine = date.fromordinal(derniere.toordinal() + round(rythme))
        signaux.append(
            {
                "fournisseur": groupe[-1].fournisseur,
                "cle": cle,
                "derniere": derniere.isoformat(),
                "prochaine": prochaine.isoformat(),
                "rythme_jours": round(rythme),
                "retard_jours": retard,
                "nombre_factures": len(jours),
            }
        )

    signaux.sort(key=lambda signal: signal["retard_jours"], reverse=True)
    if signaux:
        logger.debug(
            "Factures peut-etre manquantes : %s",
            ", ".join(signal["fournisseur"] for signal in signaux),
        )
    return {"total": len(signaux), "fournisseurs": signaux}
