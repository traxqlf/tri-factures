"""Controle unique des montants et de la ventilation TVA.

Le pipeline et l'export comptable appellent les memes fonctions. Une facture
acceptee au tri ne peut donc pas etre refusee autrement a l'export, et
inversement.
"""

from __future__ import annotations

import math
from collections.abc import Iterable, Mapping
from typing import Any

from src.config import MONTANT_MAXIMUM, TOLERANCE_MATH, TOLERANCE_TVA

#: Taux acceptes par le controle, meme si tous n'ont pas de compte comptable.
TAUX_TVA_PLAUSIBLES = (0.0, 2.1, 5.5, 8.5, 10.0, 20.0)

#: Compte de TVA deductible par taux (taux en pourcentage).
COMPTES_TVA: dict[float, str] = {
    20.0: "445660",
    10.0: "445661",
    5.5: "445662",
    2.1: "445663",
}


def _nombre(valeur: Any) -> float | None:
    """Convertit une valeur en nombre, ou retourne None si c'est impossible."""
    try:
        return float(valeur)
    except (TypeError, ValueError):
        return None


def compte_tva(taux: float) -> str | None:
    """Compte de TVA deductible du taux exact, ou None s'il n'existe pas."""
    valeur = _nombre(taux)
    if valeur is None or not math.isfinite(valeur):
        return None
    for connu, compte in COMPTES_TVA.items():
        if abs(connu - valeur) <= 0.01:
            return compte
    return None


def _ligne_sans_compte(taux: Any, montant: float) -> bool:
    """Vrai si la ligne porte une TVA positive sans compte comptable."""
    return montant > 0 and compte_tva(taux) is None


def _lire_ligne(ligne: Any) -> tuple[float | None, float | None, float | None]:
    """Lit une ligne de ventilation, qu'elle soit un objet ou un dictionnaire."""
    if isinstance(ligne, Mapping):
        taux = ligne.get("taux", 0.0)
        base = ligne.get("base_ht", 0.0)
        montant = ligne.get("montant_tva", 0.0)
    else:
        taux = getattr(ligne, "taux", 0.0)
        base = getattr(ligne, "base_ht", 0.0)
        montant = getattr(ligne, "montant_tva", 0.0)
    return _nombre(taux), _nombre(base), _nombre(montant)


def anomalies_montants(
    montant_ht: float,
    montant_tva_total: float,
    montant_ttc: float,
) -> list[str]:
    """Controle les montants et HT + TVA = TTC (tolerance TOLERANCE_MATH)."""
    anomalies: list[str] = []
    ht = _nombre(montant_ht)
    tva = _nombre(montant_tva_total)
    ttc = _nombre(montant_ttc)
    for libelle, valeur in (
        ("Montant HT", ht),
        ("TVA", tva),
        ("Montant TTC", ttc),
    ):
        if valeur is None or not math.isfinite(valeur):
            anomalies.append(f"{libelle} illisible (valeur non finie)")
        elif valeur < 0:
            anomalies.append(
                f"{libelle} négatif ({valeur:.2f} €) : un avoir doit être "
                "normalisé en positif avant enregistrement"
            )
        elif valeur > MONTANT_MAXIMUM:
            anomalies.append(
                f"{libelle} supérieur à {MONTANT_MAXIMUM:,.0f} € : "
                "lecture probablement erronée"
            )

    if (
        ht is None
        or tva is None
        or ttc is None
        or not math.isfinite(ht)
        or not math.isfinite(tva)
        or not math.isfinite(ttc)
    ):
        return anomalies
    ecart = abs((ht + tva) - ttc)
    if ecart > TOLERANCE_MATH:
        anomalies.append(
            "Contrôle mathématique en échec : "
            f"HT ({ht:.2f}) + TVA ({tva:.2f}) = {ht + tva:.2f}, "
            f"TTC lu = {ttc:.2f}, écart = {ecart:.2f} € "
            f"(tolérance {TOLERANCE_MATH:.2f} €)"
        )
    return anomalies


def anomalies_ventilation(
    montant_ht: float,
    montant_tva_total: float,
    lignes: Iterable[Any],
) -> list[str]:
    """Retourne les anomalies de ventilation TVA (liste vide si tout est coherent).

    Les montants HT, TVA et TTC sont verifies par `anomalies_montants`.
    Pour un controle complet, utiliser `anomalies_facture`.
    Le controle couvre :
    - la presence du detail des qu'une TVA non nulle existe ;
    - la somme des bases, qui doit correspondre au HT ;
    - le calcul base x taux, qui doit correspondre a la TVA de la ligne ;
    - la somme des TVA, qui doit correspondre au total annonce ;
    - le compte comptable de chaque taux non nul.

    Les ecarts admis sont ceux de `TOLERANCE_TVA` : un centime de trop ou de
    moins est refuse. Le pipeline et l'export appellent la meme fonction avec
    les memes reglages.
    """
    anomalies: list[str] = []
    ht = _nombre(montant_ht)
    total = _nombre(montant_tva_total)

    details = list(lignes or [])
    if total is not None and math.isfinite(total) and total > 0 and not details:
        anomalies.append(
            "Ventilation TVA absente : une facture avec de la TVA doit "
            "indiquer le detail par taux."
        )
    if not details:
        return anomalies

    bases: list[float] = []
    montants: list[float] = []
    lignes_valides = True
    for index, ligne in enumerate(details, start=1):
        taux, base, montant = _lire_ligne(ligne)
        if (
            taux is None
            or base is None
            or montant is None
            or not math.isfinite(taux)
            or not math.isfinite(base)
            or not math.isfinite(montant)
        ):
            anomalies.append(f"Ventilation TVA {index} illisible (valeur non finie)")
            lignes_valides = False
            continue
        if not any(abs(taux - plausible) <= 0.01 for plausible in TAUX_TVA_PLAUSIBLES):
            anomalies.append(
                f"Taux de TVA inhabituel : {taux:g} % "
                f"(attendu : {', '.join(f'{t:g}' for t in TAUX_TVA_PLAUSIBLES)} %)"
            )
        if base < 0 or montant < 0:
            anomalies.append(
                f"Ventilation TVA {index} négative (base {base:.2f}, "
                f"TVA {montant:.2f}) : les montants doivent être positifs"
            )
            lignes_valides = False
            continue
        attendu = round(base * taux / 100.0, 2)
        if abs(attendu - montant) > TOLERANCE_TVA:
            anomalies.append(
                f"Ventilation TVA {index} incohérente : "
                f"{base:.2f} × {taux:g} % = {attendu:.2f} €, "
                f"TVA lue = {montant:.2f} €"
            )
        if _ligne_sans_compte(taux, montant):
            anomalies.append(
                f"Taux de TVA {taux:g} % sans compte comptable : "
                "vérifiez le taux ou ajoutez son compte."
            )
        bases.append(base)
        montants.append(montant)

    if lignes_valides and ht is not None and math.isfinite(ht):
        somme_bases = round(sum(bases), 2)
        if abs(somme_bases - ht) > TOLERANCE_TVA:
            anomalies.append(
                "Ventilation TVA incohérente : somme des bases = "
                f"{somme_bases:.2f} €, HT annoncé = {ht:.2f} €"
            )
    if lignes_valides and total is not None and math.isfinite(total):
        somme_tva = round(sum(montants), 2)
        if abs(somme_tva - total) > TOLERANCE_TVA:
            anomalies.append(
                "Ventilation TVA incohérente : détail = "
                f"{somme_tva:.2f} €, total annoncé = {total:.2f} €"
            )
    return anomalies


def anomalies_facture(
    montant_ht: float,
    montant_tva_total: float,
    montant_ttc: float,
    lignes: Iterable[Any],
) -> list[str]:
    """Controle complet d'une facture : montants, puis ventilation TVA."""
    return [
        *anomalies_montants(montant_ht, montant_tva_total, montant_ttc),
        *anomalies_ventilation(montant_ht, montant_tva_total, lignes),
    ]


def _lignes_document(document: Any) -> list[Any]:
    """Lignes de ventilation d'une facture en base ou extraite d'un PDF."""
    lignes = getattr(document, "ventilation", None)
    if lignes is None:
        lignes = getattr(document, "ventilation_tva", [])
    return list(lignes or [])


def taux_sans_compte(lignes: Iterable[Any]) -> list[float]:
    """Taux de TVA positifs de la ventilation qui n'ont pas de compte comptable."""
    taux: list[float] = []
    for ligne in lignes or []:
        valeur_taux, _base, montant = _lire_ligne(ligne)
        if (
            valeur_taux is None
            or montant is None
            or not math.isfinite(valeur_taux)
            or not math.isfinite(montant)
        ):
            continue
        if _ligne_sans_compte(valeur_taux, montant):
            arrondi = round(float(valeur_taux), 2)
            if arrondi not in taux:
                taux.append(arrondi)
    return sorted(taux)


def factures_taux_sans_compte(
    factures: Iterable[Any],
) -> list[tuple[Any, list[float]]]:
    """Factures dont un taux de TVA positif n'a pas de compte comptable.

    Controle en lecture seule : aucune facture n'est modifiee.
    """
    resultats: list[tuple[Any, list[float]]] = []
    for facture in factures:
        taux = taux_sans_compte(_lignes_document(facture))
        if taux:
            resultats.append((facture, taux))
    return resultats


def cumuler_par_taux(lignes: Iterable[Any]) -> dict[float, tuple[float, float]]:
    """Cumule la base HT et la TVA par taux de ventilation."""
    cumul: dict[float, list[float]] = {}
    for ligne in lignes or []:
        taux, base, montant = _lire_ligne(ligne)
        if (
            taux is None
            or base is None
            or montant is None
            or not math.isfinite(taux)
            or not math.isfinite(base)
            or not math.isfinite(montant)
        ):
            continue
        valeurs = cumul.setdefault(round(abs(taux), 2), [0.0, 0.0])
        valeurs[0] += abs(base)
        valeurs[1] += abs(montant)
    return {taux: (valeurs[0], valeurs[1]) for taux, valeurs in cumul.items()}


def detail_tva_reel(lignes: Iterable[Any]) -> bool:
    """Vrai si la ventilation porte un vrai detail par taux.

    Un Factur-X sans detail par taux produit une ligne unique a 0 % avec de la
    TVA : ce repli ne permet pas de comparer les taux avec un avoir.
    """
    details = list(lignes or [])
    if not details:
        return False
    if len(details) == 1:
        taux, _base, montant = _lire_ligne(details[0])
        if (
            taux is not None
            and montant is not None
            and abs(taux) <= 0.01
            and montant > 0
        ):
            return False
    return True


def _montants(document: Any) -> tuple[float, float, float]:
    """Montants HT, TVA et TTC positifs d'un document."""
    return (
        abs(float(getattr(document, "montant_ht", 0.0) or 0.0)),
        abs(float(getattr(document, "montant_tva_total", 0.0) or 0.0)),
        abs(float(getattr(document, "montant_ttc", 0.0) or 0.0)),
    )


def anomalies_avoir(
    avoir: Any,
    origine: Any,
    avoirs_precedents: Iterable[Any] = (),
) -> list[str]:
    """Controle un avoir par rapport a sa facture d'origine.

    Le cumul des avoirs deja lies et du nouvel avoir ne doit pas depasser les
    montants de la facture d'origine. Chaque taux de TVA de l'avoir doit
    exister sur la facture et rester dans sa base et sa TVA.
    """
    anomalies: list[str] = []
    precedents = list(avoirs_precedents or [])
    ht, tva_total, ttc = _montants(avoir)
    for precedent in precedents:
        p_ht, p_tva, p_ttc = _montants(precedent)
        ht += p_ht
        tva_total += p_tva
        ttc += p_ttc
    ht_origine, tva_origine, ttc_origine = _montants(origine)
    numero = str(getattr(origine, "numero_facture", "") or "")
    if ht > ht_origine + TOLERANCE_MATH:
        anomalies.append(
            f"Montant HT des avoirs ({ht:.2f} €) supérieur à la facture "
            f"d'origine {numero} ({ht_origine:.2f} €)."
        )
    if tva_total > tva_origine + TOLERANCE_MATH:
        anomalies.append(
            f"TVA des avoirs ({tva_total:.2f} €) supérieure à la TVA de la "
            f"facture d'origine {numero} ({tva_origine:.2f} €)."
        )
    if ttc > ttc_origine + TOLERANCE_MATH:
        anomalies.append(
            f"Montant TTC des avoirs ({ttc:.2f} €) supérieur à la facture "
            f"d'origine {numero} ({ttc_origine:.2f} €)."
        )

    lignes_origine = _lignes_document(origine)
    if detail_tva_reel(lignes_origine):
        taux_origine = cumuler_par_taux(lignes_origine)
        lignes_avoirs: list[Any] = []
        for precedent in precedents:
            lignes_avoirs.extend(_lignes_document(precedent))
        lignes_avoir = _lignes_document(avoir)
        if lignes_avoir:
            lignes_avoirs.extend(lignes_avoir)
        else:
            lignes_avoirs.append(
                {
                    "taux": 0.0,
                    "base_ht": abs(float(avoir.montant_ht)),
                    "montant_tva": abs(float(avoir.montant_tva_total)),
                }
            )
        for taux, (base_avoir, tva_avoir) in sorted(
            cumuler_par_taux(lignes_avoirs).items()
        ):
            if taux not in taux_origine:
                taux_connus = ", ".join(
                    f"{connu:g} %" for connu in sorted(taux_origine)
                )
                anomalies.append(
                    f"Taux de TVA {taux:g} % des avoirs absent de la facture "
                    f"d'origine {numero} (taux : {taux_connus})."
                )
                continue
            base_origine, tva_ligne_origine = taux_origine[taux]
            if base_avoir > base_origine + TOLERANCE_MATH:
                anomalies.append(
                    f"Base HT à {taux:g} % des avoirs ({base_avoir:.2f} €) "
                    f"supérieure à celle de la facture d'origine "
                    f"({base_origine:.2f} €)."
                )
            if tva_avoir > tva_ligne_origine + TOLERANCE_MATH:
                anomalies.append(
                    f"TVA à {taux:g} % des avoirs ({tva_avoir:.2f} €) "
                    f"supérieure à celle de la facture d'origine "
                    f"({tva_ligne_origine:.2f} €)."
                )
    return anomalies


def _lever_si_anomalies(anomalies: list[str]) -> None:
    if anomalies:
        raise ValueError(" ".join(anomalies))


def verifier_montants(
    montant_ht: float,
    montant_tva_total: float,
    montant_ttc: float,
) -> None:
    """Leve ValueError si les montants ou HT + TVA = TTC sont incoherents.

    Pour un controle complet, utiliser `verifier_facture`.
    """
    _lever_si_anomalies(
        anomalies_montants(montant_ht, montant_tva_total, montant_ttc)
    )


def verifier_ventilation(
    montant_ht: float,
    montant_tva_total: float,
    lignes: Iterable[Any],
) -> None:
    """Leve ValueError si la ventilation TVA contient une anomalie.

    Les montants HT, TVA et TTC sont verifies par `verifier_montants`.
    Pour un controle complet, utiliser `verifier_facture`.
    """
    _lever_si_anomalies(anomalies_ventilation(montant_ht, montant_tva_total, lignes))


def verifier_facture(
    montant_ht: float,
    montant_tva_total: float,
    montant_ttc: float,
    lignes: Iterable[Any],
) -> None:
    """Leve ValueError si les montants ou la ventilation TVA sont incoherents."""
    _lever_si_anomalies(
        anomalies_facture(montant_ht, montant_tva_total, montant_ttc, lignes)
    )
