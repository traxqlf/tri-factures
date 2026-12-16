"""Normalisation des noms de fournisseurs.

Deux etapes, dans cet ordre :
1. nettoyage brut (majuscules, accents, ponctuation, espaces multiples) ;
2. correspondance exacte avec la table d'alias de `config/fournisseurs.json`,
   puis suppression des mentions juridiques (SAS, SARL, SA, EURL, LTD, ...).

Le resultat est deterministe : le meme nom brut donne toujours la meme cle,
ce qui permet de l'utiliser dans la contrainte d'unicite de SQLite.
"""

from __future__ import annotations

import functools
import json
import re
import unicodedata
from typing import Any

from src.config import FICHIER_FOURNISSEURS

#: Formes juridiques retirees par defaut si le fichier JSON est absent.
_MENTIONS_DEFAUT = [
    "SAS", "SASU", "SARL", "EURL", "SA", "SNC", "SCS", "SCI", "SCA",
    "LTD", "LIMITED", "LLC", "INC", "GMBH", "BV", "NV", "SPA", "SRL",
    "SL", "AG", "PLC",
]


def _sans_accents(texte: str) -> str:
    decompose = unicodedata.normalize("NFKD", texte)
    return "".join(c for c in decompose if not unicodedata.combining(c))


def normaliser_devise(valeur: Any) -> str:
    """Code devise ISO 4217 ; EUR par defaut, symboles et noms reconnus."""
    texte = str(valeur or "").strip()
    if not texte:
        return "EUR"
    if "€" in texte:
        return "EUR"
    if "£" in texte:
        return "GBP"
    if "$" in texte:
        return "USD"
    propre = _sans_accents(texte).upper()
    mots = " ".join(re.sub(r"[^A-Z0-9]+", " ", propre).split())
    if re.search(r"\b(LIVRE|LIVRES|POUND|POUNDS|STERLING|GBP)\b", mots):
        return "GBP"
    if re.search(r"\b(DOLLAR|DOLLARS|USD)\b", mots) or mots.startswith("US "):
        return "USD"
    if re.search(r"\b(CHF|SUISSE|SUISSES|SWISS)\b", mots):
        return "CHF"
    if re.search(r"\b(EURO|EUROS|EUR)\b", mots):
        return "EUR"
    if re.search(r"\b(YEN|JPY)\b", mots):
        return "JPY"
    if re.search(r"\b(YUAN|RENMINBI|CNY)\b", mots):
        return "CNY"
    lettres = "".join(caractere for caractere in mots if caractere.isalpha())
    return lettres[:3] or "EUR"


def nettoyer_brut(texte: str) -> str:
    """Majuscules, sans accents, ponctuation -> espace, espaces compresses."""
    if not texte:
        return ""
    texte = _sans_accents(str(texte)).upper()
    texte = texte.replace("&", " ET ")
    texte = re.sub(r"[\.,;:'\"()\[\]{}/\\|*_@#!?+*=<>%$€-]", " ", texte)
    return re.sub(r"\s+", " ", texte).strip()


@functools.lru_cache(maxsize=1)
def _charger_table() -> tuple[dict[str, str], list[str]]:
    alias: dict[str, str] = {}
    mentions = list(_MENTIONS_DEFAUT)
    try:
        with FICHIER_FOURNISSEURS.open("r", encoding="utf-8") as flux:
            donnees: dict[str, Any] = json.load(flux)
        for brut, cible in (donnees.get("alias") or {}).items():
            alias[nettoyer_brut(brut)] = nettoyer_brut(cible)
        if donnees.get("mentions_juridiques"):
            mentions = [nettoyer_brut(m) for m in donnees["mentions_juridiques"]]
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        pass
    # Les mentions les plus longues d'abord ("SA A CAPITAL VARIABLE" avant "SA").
    mentions = sorted({m for m in mentions if m}, key=len, reverse=True)
    return alias, mentions


def retirer_mentions_juridiques(cle: str) -> str:
    """Retire les formes societaires isolees, en boucle jusqu'a stabilite."""
    _, mentions = _charger_table()
    resultat = cle
    for _ in range(5):
        avant = resultat
        for mention in mentions:
            motif = r"(?:^|\s)" + re.escape(mention) + r"(?=\s|$)"
            resultat = re.sub(motif, " ", resultat)
        resultat = re.sub(r"\s+", " ", resultat).strip()
        if resultat == avant:
            break
    return resultat


def normaliser_fournisseur(nom_brut: str) -> str:
    """Cle fournisseur stable utilisee en base et pour les dossiers d'archive."""
    alias, _ = _charger_table()
    cle = nettoyer_brut(nom_brut)
    if not cle:
        return "INCONNU"

    if cle in alias:
        return alias[cle]

    sans_mentions = retirer_mentions_juridiques(cle)
    if sans_mentions in alias:
        return alias[sans_mentions]

    candidate = sans_mentions or cle
    if candidate in alias:
        return alias[candidate]
    return candidate


def identite_fournisseur(nom_brut: str) -> str:
    """Identite fournisseur qui garde la forme juridique (SAS, SARL...).

    `normaliser_fournisseur` regroupe les variantes d'un meme nom pour les
    dossiers et les alias. Cette identite plus precise sert aux doublons :
    deux entites comme ACME SAS et ACME SARL ne doivent pas etre confondues.
    """
    alias, _ = _charger_table()
    cle = nettoyer_brut(nom_brut)
    if not cle:
        return "INCONNU"
    if cle in alias:
        return alias[cle]
    return cle


def _forme_juridique(identite: str) -> str:
    """Forme societaire presente dans une identite nettoyee, ou chaine vide."""
    _, mentions = _charger_table()
    for mention in mentions:
        if re.search(r"(?:^|\s)" + re.escape(mention) + r"(?=\s|$)", identite):
            return mention
    return ""


def forme_juridique(nom_brut: str) -> str:
    """Forme societaire connue (SAS, SARL...), ou chaine vide."""
    return _forme_juridique(identite_fournisseur(nom_brut))


def meme_entite(un: str, autre: str) -> bool:
    """Vrai si deux noms designent probablement le meme fournisseur.

    La forme juridique tranche quand elle est connue des deux cotes :
    ACME SAS et ACME SARL sont deux entites distinctes. Un nom sans forme
    juridique (ACME) reste rapproche de sa variante (ACME SAS).
    """
    identite_un = identite_fournisseur(un)
    identite_autre = identite_fournisseur(autre)
    if identite_un == identite_autre:
        return True
    if normaliser_fournisseur(un) != normaliser_fournisseur(autre):
        return False
    forme_un = _forme_juridique(identite_un)
    forme_autre = _forme_juridique(identite_autre)
    if forme_un and forme_autre and forme_un != forme_autre:
        return False
    return True


def cle_numero(numero: str) -> str:
    """Forme comparable d'un numero de facture.

    « FA-2026-001 », « FA 2026 001 » et « fa2026001 » donnent la meme cle :
    sans cela, la meme facture relue avec une ponctuation differente passait
    les deux verrous anti-doublon et creait une seconde ligne.
    """
    return re.sub(r"[^A-Z0-9]", "", _sans_accents(str(numero or "")).upper())


def slug_fichier(nom: str) -> str:
    """Forme un nom sur pour le systeme de fichiers (dossiers et fichiers)."""
    nettoye = nettoyer_brut(nom)
    nettoye = re.sub(r"[^A-Z0-9 ]", "", nettoye)
    nettoye = re.sub(r"\s+", "_", nettoye).strip("_")
    return nettoye or "INCONNU"
