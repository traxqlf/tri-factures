"""Controle de l'identite habituelle d'un fournisseur.

L'application memorise, pour chaque fournisseur deja accepte, les valeurs
habituelles du destinataire (l'entreprise cliente), du SIREN, du numero de
TVA et de l'IBAN. Une facture qui s'ecarte de ces valeurs n'est pas
comptabilisee pendant le tri : elle part dans « A valider » pour verification.

Les premieres valeurs rencontrees sont acceptees sans controle. Une facture
sans valeur (champ vide) n'est jamais bloquee pour ce motif.
"""

from __future__ import annotations

import re
from collections.abc import Mapping
from typing import Any

from src.normalisation import meme_entite, nettoyer_brut

CHAMPS_IDENTITE = ("destinataire", "siren", "numero_tva", "iban")

#: Libelles lisibles, dans l'ordre d'affichage des motifs.
_LIBELLES = (
    ("destinataire", "Destinataire inhabituel"),
    ("siren", "SIREN inhabituel"),
    ("numero_tva", "Numéro de TVA inhabituel"),
    ("iban", "IBAN nouveau pour ce fournisseur"),
)

#: Reponses d'IA ou mentions qui ne sont pas de vraies valeurs d'identite.
_VALEURS_FACTICES = {
    "NA",
    "N A",
    "NEANT",
    "NON RENSEIGNE",
    "NON RENSEIGNEE",
    "INCONNU",
    "INCONNUE",
    "AUCUN",
    "AUCUNE",
    "0",
}


def _factice(texte: str) -> bool:
    cle = nettoyer_brut(texte)
    return not cle or cle in _VALEURS_FACTICES


def nettoyer_destinataire(valeur: Any) -> str:
    """Nom du destinataire lisible : espaces normalises, casse conservee."""
    texte = " ".join(str(valeur or "").split())
    return "" if _factice(texte) else texte


def normaliser_siren(valeur: Any) -> str:
    """SIREN a 9 chiffres, ou SIRET de 14 chiffres ramene a 9 chiffres."""
    brut = str(valeur or "").strip()
    if brut and re.search(r"[^0-9\s.\-]", brut):
        return ""
    chiffres = re.sub(r"\D", "", brut)
    if len(chiffres) not in (9, 14) or not chiffres.strip("0"):
        return ""
    return chiffres[:9]


def normaliser_tva(valeur: Any) -> str:
    """Numero de TVA comparable et plausible, sinon chaine vide.

    Format attendu : deux lettres de pays puis 2 a 13 caracteres alphanumeriques,
    dont au moins 4 chiffres. Les valeurs factices (« N/A », « NEANT »...) sont
    refusees pour ne pas devenir la reference du fournisseur.
    """
    texte = re.sub(r"[^A-Z0-9]", "", str(valeur or "").upper())
    if len(texte) > 15 or not re.fullmatch(r"[A-Z]{2}[0-9A-Z]{2,13}", texte):
        return ""
    if sum(caractere.isdigit() for caractere in texte) < 4:
        return ""
    return texte


def normaliser_iban(valeur: Any) -> str:
    """IBAN comparable et plausible (2 lettres, 2 chiffres, 11 a 30 caracteres)."""
    texte = re.sub(r"[^A-Z0-9]", "", str(valeur or "").upper())
    if not re.fullmatch(r"[A-Z]{2}[0-9]{2}[A-Z0-9]{11,30}", texte):
        return ""
    return texte


def nettoyer_champ(cle: str, valeur: Any) -> str:
    """Nettoie un champ d'identite ; une valeur invalide devient vide."""
    if cle == "destinataire":
        return nettoyer_destinataire(valeur)
    if cle == "siren":
        return normaliser_siren(valeur)
    if cle == "numero_tva":
        return normaliser_tva(valeur)
    if cle == "iban":
        return normaliser_iban(valeur)
    return ""


def champs_identite(facture: Any) -> dict[str, str]:
    """Valeurs nettoyees des quatre champs d'identite d'une facture."""
    return {
        cle: nettoyer_champ(cle, getattr(facture, cle, "")) for cle in CHAMPS_IDENTITE
    }


def _habituels(connues: Mapping[str, Any] | None) -> dict[str, set[str]]:
    resultat: dict[str, set[str]] = {}
    for cle in CHAMPS_IDENTITE:
        valeurs = connues.get(cle, ()) if connues else ()
        if isinstance(valeurs, str):
            valeurs = (valeurs,)
        resultat[cle] = {
            str(valeur).strip() for valeur in valeurs if str(valeur).strip()
        }
    return resultat


def controler(
    facture: Any,
    connues: Mapping[str, Any] | None,
) -> list[str]:
    """Motifs d'identite inhabituelle, vides si la facture est conforme.

    Args:
        facture: Facture extraite (ou objet portant les quatre champs).
        connues: Valeurs deja acceptees pour ce fournisseur, par champ.
    """
    valeurs = champs_identite(facture)
    habituels = _habituels(connues)
    motifs: list[str] = []
    for cle, libelle in _LIBELLES:
        valeur = valeurs[cle]
        connus = habituels[cle]
        if not valeur or not connus:
            continue
        if cle == "destinataire":
            if any(meme_entite(valeur, connu) for connu in connus):
                continue
        elif valeur in connus:
            continue
        affiches = " ou ".join(
            f"« {connu} »" for connu in sorted(connus, key=str.lower)
        )
        motifs.append(f"{libelle} : « {valeur} » (habituel : {affiches}).")
    return motifs
