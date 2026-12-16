"""Import des factures deja notees dans un tableau Excel de l'utilisateur.

Le gerant peut avoir tenu son propre tableau pendant des mois avant d'utiliser
le logiciel. Ce module le relit pour **n'ajouter que les factures qui manquent** :

- les colonnes sont reconnues par leur intitule (Date, Fournisseur, N° de
  facture, HT, TVA, TTC...), quel que soit leur ordre, et la ligne d'en-tete
  peut se trouver sous un titre ;
- chaque ligne est comparee a la base : meme fournisseur + meme numero + meme
  type (facture ou avoir), ou (quand le numero manque) meme fournisseur + meme
  date + meme montant + meme type. Une facture deja connue n'est jamais ajoutee
  une seconde fois ;
- les doublons presents dans le tableau lui-meme sont aussi ecartes ;
- les lignes inutilisables (totaux, sous-totaux, lignes vides) sont ignorees ;
- une ligne est refusee et n'est pas enregistree si son taux de TVA n'a pas de
  compte comptable, si sa devise n'est pas l'euro ou si ses montants HT + TVA =
  TTC sont incohérents. Le motif du refus est conserve dans le bilan.

Les factures importees n'ont pas de PDF : leur empreinte est calculee a partir
de leurs informations. Si le PDF arrive plus tard, le verrou de doublon existant
le reconnait comme deja enregistre et ne cree pas de seconde ligne.
"""

from __future__ import annotations

import hashlib
import logging
import re
import unicodedata
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

from src.database import BaseFactures, DoublonDetecte
from src.extractor import FactureExtraite, LigneTVA
from src.normalisation import identite_fournisseur, normaliser_devise
from src.tva import COMPTES_TVA, anomalies_facture, taux_sans_compte

logger = logging.getLogger(__name__)

#: Nombre de lignes fouillees en haut de chaque feuille pour trouver l'en-tete.
LIGNES_ENTETE = 25

#: Intitules reconnus, du plus precis au plus general.
_MOTIFS: tuple[tuple[str, tuple[str, ...]], ...] = (
    # « n » suffit pour une colonne intitulee « N° » (l'intitule normalise
    # devient « n ») : sans cela, le numero des factures importees etait perdu.
    ("numero", ("numero", "num facture", "n facture", "n°", " n ", "no facture", "reference")),
    ("fournisseur", ("fournisseur", "vendeur", "prestataire", "magasin", "commercant")),
    ("date", ("date",)),
    ("type", ("type", "nature", "avoir", "document")),
    ("devise", ("devise", "monnaie", "currency")),
    ("ttc", ("ttc", "toutes taxes", "total facture", "montant facture", "net a payer")),
    ("ht", ("hors taxe", "h.t", " ht", "ht ", "base")),
    ("tva", ("montant tva", "tva")),
    ("montant", ("montant", "total", "prix")),
)


def _sans_accents(texte: str) -> str:
    decompose = unicodedata.normalize("NFKD", str(texte or ""))
    return "".join(c for c in decompose if not unicodedata.combining(c))


def _normaliser_intitule(texte: Any) -> str:
    """« N° de Facture » -> « n de facture » (minuscules, sans accent ni ponctuation)."""
    texte = _sans_accents(texte).lower().replace("°", " ")
    texte = re.sub(r"[^a-z0-9]+", " ", texte)
    return f" {texte.strip()} "


def _role_colonne(intitule: Any) -> str | None:
    """Devine le role d'une colonne a partir de son intitule."""
    texte = _normaliser_intitule(intitule)
    if not texte.strip():
        return None
    # Une date d'echeance ou de paiement n'est pas la date de la facture.
    if "echeance" in texte or "paiement" in texte:
        return None
    for role, mots in _MOTIFS:
        for mot in mots:
            if mot.strip() and mot in texte:
                return role
    return None


def _cle_texte(texte: Any) -> str:
    """Numero comparable : « FA-2023/001 » et « FA 2023 001 » deviennent egaux."""
    return re.sub(r"[^A-Z0-9]", "", _sans_accents(texte).upper())


def _devise(valeur: Any) -> str:
    """Code devise ISO 4217 ; EUR par defaut, symboles et noms reconnus."""
    return normaliser_devise(valeur)


def _montant(valeur: Any) -> float | None:
    """Convertit 1 234,56 / « 1.234,56 € » / (12,00) / -12 en nombre."""
    if valeur is None or isinstance(valeur, bool):
        return None
    if isinstance(valeur, (int, float)):
        return float(valeur)
    texte = str(valeur).strip()
    if not texte:
        return None
    negatif = texte.startswith("(") and texte.endswith(")") or texte.rstrip().endswith("-")
    texte = texte.strip("()").replace("€", "").replace("EUR", "").replace("%", "")
    texte = texte.replace("\u202f", "").replace("\u00a0", "").replace(" ", "")
    texte = texte.replace("-", "") if negatif else texte
    if "," in texte and "." in texte:
        # Le dernier separateur est le decimal.
        if texte.rfind(",") > texte.rfind("."):
            texte = texte.replace(".", "").replace(",", ".")
        else:
            texte = texte.replace(",", "")
    else:
        texte = texte.replace(",", ".")
    try:
        nombre = float(texte)
    except ValueError:
        return None
    return -nombre if negatif else nombre


def _date_iso(valeur: Any) -> str | None:
    """Reconnait les dates Excel (vraies dates, numeros de serie) et le texte."""
    if isinstance(valeur, datetime):
        return valeur.date().isoformat()
    if isinstance(valeur, date):
        return valeur.isoformat()
    if isinstance(valeur, (int, float)) and not isinstance(valeur, bool):
        if 20000 <= float(valeur) <= 80000:  # 1954 .. 2119 environ
            try:
                return from_excel(float(valeur)).date().isoformat()
            except (ValueError, OverflowError):
                return None
        return None

    texte = _sans_accents(valeur).strip()
    if not texte:
        return None
    trouve = re.search(r"(\d{1,4})[./-](\d{1,2})[./-](\d{1,4})", texte)
    if not trouve:
        return _date_en_lettres(texte)
    premier, deuxieme, troisieme = (int(g) for g in trouve.groups())
    if premier > 31:  # AAAA-MM-JJ
        annee, mois, jour = premier, deuxieme, troisieme
    elif troisieme < 100:  # JJ/MM/AA
        annee = 2000 + troisieme if troisieme <= 68 else 1900 + troisieme
        mois, jour = deuxieme, premier
    else:
        jour, mois, annee = premier, deuxieme, troisieme
    try:
        return date(annee, mois, jour).isoformat()
    except ValueError:
        return None


MOIS_EN_LETTRES = {
    "janvier": 1, "fevrier": 2, "mars": 3, "avril": 4, "mai": 5, "juin": 6,
    "juillet": 7, "aout": 8, "septembre": 9, "octobre": 10, "novembre": 11,
    "decembre": 12,
}


def _date_en_lettres(texte: str) -> str | None:
    """« 5 novembre 2026 », « Facture du 5 novembre 2026 » ou « novembre 2026 »."""
    minuscules = _sans_accents(texte).lower()
    trouve = next(
        ((nom, numero) for nom, numero in MOIS_EN_LETTRES.items() if nom in minuscules),
        None,
    )
    if trouve is None:
        return None
    nom_mois, mois = trouve
    annee = re.search(r"\b(19|20)\d{2}\b", minuscules)
    if not annee:
        return None
    # Le jour se trouve juste avant le nom du mois : « Facture du 5 novembre ».
    debut = minuscules[: minuscules.find(nom_mois)]
    jours = re.findall(r"\b(\d{1,2})(?:er)?\b", debut)
    jour = jours[-1] if jours else "1"
    try:
        return date(int(annee.group(0)), mois, int(jour)).isoformat()
    except ValueError:
        return None


def _est_une_ligne_de_total(fournisseur: str, numero: str, date_iso: str | None) -> bool:
    texte = _sans_accents(fournisseur).strip().upper()
    if texte.startswith(("TOTAL", "SOUS TOTAL", "SOUS-TOTAL", "TOTAUX")):
        return True
    return not fournisseur and not numero and not date_iso


def _ventilation(montant_ht: float, montant_tva: float) -> list[LigneTVA]:
    """Deduit le taux de TVA a partir du HT et de la TVA du tableau.

    Le taux est d'abord cherche parmi les taux qui ont un compte comptable
    (20, 10, 5,5, 2,1 %) en comparant la TVA arrondie au centime : les petits
    montants arrondis (0,50 HT / 0,03 TVA -> 5,5 %) restent ainsi reconnus.
    A defaut, le taux exact est conserve (8,5 %...) : le tableau de TVA lui
    ouvre sa propre colonne, et `importer` refuse la ligne s'il n'a pas de
    compte comptable.
    """
    if montant_ht <= 0:
        return []
    base = round(montant_ht, 2)
    tva = round(montant_tva, 2)
    if montant_tva <= 0:
        return [LigneTVA(taux=0.0, base_ht=base, montant_tva=0.0)]
    taux_brut = montant_tva / montant_ht * 100
    proches = [
        taux_compte
        for taux_compte in COMPTES_TVA
        if abs(round(base * taux_compte / 100.0, 2) - tva) <= 0.001
    ]
    if proches:
        taux = min(proches, key=lambda taux_compte: abs(taux_compte - taux_brut))
    else:
        taux = round(taux_brut, 2)
    return [
        LigneTVA(
            taux=round(taux, 2),
            base_ht=base,
            montant_tva=tva,
        )
    ]


def _trouver_entete(feuille: Any) -> tuple[int, dict[str, int]] | None:
    """Cherche la ligne d'en-tete et associe chaque role a une colonne."""
    meilleure: tuple[int, dict[str, int]] | None = None
    derniere_ligne = min(feuille.max_row or 0, LIGNES_ENTETE)
    for index_ligne, ligne in enumerate(
        feuille.iter_rows(min_row=1, max_row=derniere_ligne, values_only=True), start=1
    ):
        colonnes: dict[str, int] = {}
        for index_colonne, valeur in enumerate(ligne, start=1):
            role = _role_colonne(valeur)
            if role and role not in colonnes:
                colonnes[role] = index_colonne
        if "date" not in colonnes or "fournisseur" not in colonnes:
            continue
        if not any(role in colonnes for role in ("numero", "ht", "ttc", "tva", "montant")):
            continue
        if meilleure is None or len(colonnes) > len(meilleure[1]):
            meilleure = (index_ligne, colonnes)
    return meilleure


def _valeur(ligne: tuple[Any, ...], colonnes: dict[str, int], role: str) -> Any:
    index = colonnes.get(role)
    if index is None or index > len(ligne):
        return None
    return ligne[index - 1]


def _lire_lignes(
    feuille: Any, entete: tuple[int, dict[str, int]]
) -> tuple[list[dict[str, Any]], int]:
    """Transforme les lignes du tableau en factures lisibles (sans les totaux).

    Returns:
        (factures lisibles, nombre de lignes inutilisables faute de date)
    """
    index_entete, colonnes = entete
    resultats: list[dict[str, Any]] = []
    sans_date = 0
    for ligne in feuille.iter_rows(min_row=index_entete + 1, values_only=True):
        if ligne is None or all(valeur is None for valeur in ligne):
            continue
        fournisseur = str(_valeur(ligne, colonnes, "fournisseur") or "").strip()
        numero = _valeur(ligne, colonnes, "numero")
        numero = "" if numero is None else str(numero).strip()
        if numero.endswith(".0") and numero[:-2].isdigit():
            numero = numero[:-2]
        date_iso = _date_iso(_valeur(ligne, colonnes, "date"))
        if _est_une_ligne_de_total(fournisseur, numero, date_iso):
            continue

        type_texte = _sans_accents(_valeur(ligne, colonnes, "type") or "").lower()
        if any(mot in type_texte for mot in ("devis", "bon de livraison", "proforma")):
            continue  # ce n'est pas une facture : rien a comptabiliser

        if not date_iso:
            sans_date += 1
            continue

        ttc = _montant(_valeur(ligne, colonnes, "ttc"))
        if ttc is None:
            ttc = _montant(_valeur(ligne, colonnes, "montant"))
        ht = _montant(_valeur(ligne, colonnes, "ht"))
        tva = _montant(_valeur(ligne, colonnes, "tva"))
        if ttc is None and ht is None:
            continue
        if ttc is None:
            ttc = (ht or 0.0) + (tva or 0.0)
        if ht is None:
            ht = ttc - (tva or 0.0)
        if tva is None:
            tva = ttc - ht

        avoir = (
            "avoir" in type_texte
            or "credit" in type_texte
            or ttc < 0
            or ht < 0
        )
        ligne_lue: dict[str, Any] = {
            "fournisseur": fournisseur,
            "numero": numero,
            "date": date_iso,
            "ht": abs(round(ht, 2)),
            "tva": abs(round(tva, 2)),
            "ttc": abs(round(ttc, 2)),
            "avoir": avoir,
        }
        if "devise" in colonnes:
            ligne_lue["devise"] = _devise(_valeur(ligne, colonnes, "devise"))
        resultats.append(ligne_lue)
    return resultats, sans_date


def _taux_sans_compte(ventilation: list[LigneTVA]) -> list[float]:
    """Taux de TVA avec un montant positif mais sans compte comptable."""
    return taux_sans_compte(ventilation)


def _facture(ligne: dict[str, Any]) -> FactureExtraite:
    return FactureExtraite(
        type_document="avoir" if ligne["avoir"] else "facture",
        fournisseur_brut=ligne["fournisseur"],
        numero_facture=ligne["numero"],
        date_facture=ligne["date"],
        montant_ht=ligne["ht"],
        ventilation_tva=_ventilation(ligne["ht"], ligne["tva"]),
        montant_tva_total=ligne["tva"],
        montant_ttc=ligne["ttc"],
        est_un_avoir=bool(ligne["avoir"]),
        devise=str(ligne.get("devise") or "EUR"),
    )


def _empreinte(fournisseur_normalise: str, ligne: dict[str, Any]) -> str:
    """Empreinte stable, propre aux factures importees (aucun PDF a lire)."""
    graine = (
        f"import|{fournisseur_normalise}|{_cle_texte(ligne['numero'])}|"
        f"{ligne['date']}|{ligne['ttc']:.2f}|{ligne['avoir']}"
    )
    return hashlib.sha256(graine.encode("utf-8")).hexdigest()


def _numero_de_secours(ligne: dict[str, Any]) -> str:
    """Quand le tableau n'a pas de numero, on fabrique une cle stable et lisible."""
    return f"{ligne['date']} (sans numéro, {ligne['ttc']:.2f} EUR)"


def importer(chemin: Path | str, base: BaseFactures | None = None) -> dict[str, Any]:
    """Ajoute a la base les seules factures du tableau qui n'y sont pas encore.

    Returns:
        Un bilan lisible par l'interface : lignes lues, ajoutees, deja
        presentes, ignorees, et le nom du fichier.
    """
    fichier = Path(chemin)
    base = base or BaseFactures()
    taux_refuses: list[float] = []
    motifs_refuses: list[str] = []
    bilan: dict[str, Any] = {
        "fichier": fichier.name,
        "lues": 0,
        "ajoutees": 0,
        "deja_presentes": 0,
        "ignorees": 0,
        "refusees": 0,
        "taux_refuses": taux_refuses,
        "motifs_refuses": motifs_refuses,
        "erreur": "",
    }

    try:
        classeur = load_workbook(fichier, data_only=True)
    except Exception as exc:
        logger.warning("Tableau Excel illisible (%s) : %s", fichier, exc)
        bilan["erreur"] = "Le fichier n'a pas pu être lu. Vérifiez qu'il s'agit bien d'un tableau Excel."
        return bilan

    existantes = base.toutes_les_factures()
    numeros_connus = {
        (
            identite_fournisseur(facture.fournisseur_brut or facture.fournisseur),
            _cle_texte(facture.numero_facture),
            "AVOIR" if facture.type == "AVOIR" else "FACTURE",
        )
        for facture in existantes
        if _cle_texte(facture.numero_facture)
    }
    montants_connus = {
        (
            identite_fournisseur(facture.fournisseur_brut or facture.fournisseur),
            facture.date_facture,
            round(facture.montant_ttc, 2),
            "AVOIR" if facture.type == "AVOIR" else "FACTURE",
        )
        for facture in existantes
    }
    numeros_vus: set[tuple[str, str, str]] = set()
    montants_vus: set[tuple[str, str, float, str]] = set()

    try:
        for feuille in classeur.worksheets:
            entete = _trouver_entete(feuille)
            if entete is None:
                continue
            lignes, sans_date = _lire_lignes(feuille, entete)
            bilan["ignorees"] += sans_date
            for ligne in lignes:
                bilan["lues"] += 1
                fournisseur_identite = identite_fournisseur(ligne["fournisseur"])
                type_ligne = "AVOIR" if ligne["avoir"] else "FACTURE"
                cle_numero = _cle_texte(ligne["numero"])
                cle_montant = (
                    fournisseur_identite,
                    ligne["date"],
                    round(ligne["ttc"], 2),
                    type_ligne,
                )

                deja = False
                if cle_numero:
                    deja = (
                        fournisseur_identite,
                        cle_numero,
                        type_ligne,
                    ) in numeros_connus
                if not deja and not cle_numero:
                    deja = cle_montant in montants_connus
                if deja:
                    bilan["deja_presentes"] += 1
                    continue

                # Doublons a l'interieur du tableau lui-meme.
                if cle_numero and (
                    fournisseur_identite,
                    cle_numero,
                    type_ligne,
                ) in numeros_vus:
                    bilan["deja_presentes"] += 1
                    continue
                if not cle_numero and cle_montant in montants_vus:
                    bilan["deja_presentes"] += 1
                    continue

                if not ligne["numero"]:
                    ligne["numero"] = _numero_de_secours(ligne)

                facture = _facture(ligne)
                taux_sans_compte = _taux_sans_compte(facture.ventilation_tva)
                anomalies = anomalies_facture(
                    facture.montant_ht,
                    facture.montant_tva_total,
                    facture.montant_ttc,
                    facture.ventilation_tva,
                )
                if facture.devise != "EUR":
                    anomalies.append(
                        f"devise étrangère ({facture.devise}) : seules les factures "
                        "en euros sont comptabilisées"
                    )
                if taux_sans_compte or anomalies:
                    raisons = list(anomalies)
                    if not raisons and taux_sans_compte:
                        liste_taux = ", ".join(
                            f"{taux:g} %".replace(".", ",") for taux in taux_sans_compte
                        )
                        raisons.append(
                            f"taux de TVA sans compte comptable ({liste_taux})"
                        )
                    if not raisons:
                        raisons.append("données incohérentes")
                    logger.warning(
                        "Ligne de tableau refusee (%s) : %s %s",
                        " ; ".join(raisons),
                        facture.fournisseur_brut or "sans fournisseur",
                        facture.numero_facture,
                    )
                    bilan["refusees"] += 1
                    for taux in taux_sans_compte:
                        if taux not in taux_refuses:
                            taux_refuses.append(taux)
                    for raison in raisons:
                        if raison not in motifs_refuses:
                            motifs_refuses.append(raison)
                    continue

                try:
                    base.enregistrer(
                        facture,
                        _empreinte(fournisseur_identite, ligne),
                        source="Tableau Excel",
                        fichier_source=fichier.name,
                        fichier_archive="",
                    )
                except DoublonDetecte:
                    bilan["deja_presentes"] += 1
                    continue
                except Exception:
                    logger.exception("Ligne de tableau non importee : %s", ligne)
                    bilan["ignorees"] += 1
                    continue

                bilan["ajoutees"] += 1
                if cle_numero:
                    numeros_connus.add(
                        (fournisseur_identite, cle_numero, type_ligne)
                    )
                    numeros_vus.add((fournisseur_identite, cle_numero, type_ligne))
                montants_connus.add(cle_montant)
                montants_vus.add(cle_montant)
    finally:
        classeur.close()

    if bilan["lues"] == 0 and not bilan["erreur"]:
        bilan["erreur"] = (
            "Aucune facture reconnue dans ce fichier. Il faut au moins une colonne "
            "Date et une colonne Fournisseur."
        )
    logger.info(
        "Import Excel %s : %d lue(s), %d ajoutee(s), %d deja presente(s), "
        "%d ignoree(s), %d refusee(s).",
        fichier.name,
        bilan["lues"],
        bilan["ajoutees"],
        bilan["deja_presentes"],
        bilan["ignorees"],
        bilan["refusees"],
    )
    return bilan
