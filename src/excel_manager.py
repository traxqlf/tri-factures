"""Mise a jour des deux classeurs Excel.

`data/suivi_factures.xlsx`
    Toutes les factures, triees par date croissante, avec les montants negatifs
    pour les avoirs. Le classeur est entierement reconstruit depuis SQLite a
    chaque execution : c'est ce qui garantit l'absence de doublon et l'ordre
    chronologique, quelle que soit la quantite de factures traitees.

`data/calcul_tva.xlsx`
    Deux feuilles :
    - "Detail" : une ligne par (facture, taux de TVA), avec le fournisseur —
      source des formules ;
    - "Calcul TVA" : un mois par ligne, le nom des fournisseurs du mois, puis
      une colonne Base/TVA par taux (20 %, 10 %, 5,5 %, 0 %). Les formules
      `SUMIFS` restent actives apres chaque execution et se recalculent a
      l'ouverture dans Excel.

Note : dans le format .xlsx, les formules sont stockees en anglais
(`SUMIFS`), qu'Excel affiche automatiquement en `SOMME.SI.ENS` sur une
interface francaise. Ecrire litteralement "SOMME.SI.ENS" dans le fichier
produirait une erreur #NOM? a l'ouverture.
"""

from __future__ import annotations

import logging
import os
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import Cell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from src import ecriture_atomique, paiements
from src.config import SUIVI_XLSX, TAUX_TVA_SUPPORTES, TVA_XLSX
from src.database import BaseFactures, FactureEnBase

logger = logging.getLogger(__name__)

_EN_TETE_FILL = PatternFill("solid", fgColor="1F3864")
_EN_TETE_FONT = Font(color="FFFFFF", bold=True)
_TOTAL_FONT = Font(bold=True)
_BORDURE = Border(bottom=Side(style="thin", color="BFBFBF"))
_FORMAT_EURO = '#,##0.00\\ "€"'
_FORMAT_DATE = "dd/mm/yyyy"


def _montant_signe(facture: FactureEnBase, montant: float) -> float:
    """Applique le signe de l'avoir une seule fois, en valeur absolue."""
    if facture.type == "AVOIR":
        return -abs(float(montant))
    return float(montant)


def _sauvegarder_classeur(classeur: Workbook, destination: Path) -> None:
    """Ecrit le classeur dans un temporaire, puis remplace l'ancien fichier."""
    with ecriture_atomique.fichier_temporaire(destination) as temporaire:
        classeur.save(temporaire)
        os.replace(temporaire, destination)


def _valeur_date(iso: str) -> date | str:
    """Convertit AAAA-MM-JJ en vraie date Excel, affichee jj/mm/aaaa.

    Une vraie date (et non du texte) permet aussi de trier et de filtrer
    correctement dans Excel comme dans Numbers.
    """
    try:
        return datetime.strptime(str(iso), "%Y-%m-%d").date()
    except (TypeError, ValueError):
        logger.debug("Date illisible ecrite telle quelle : %r", iso)
        return str(iso or "")


def _ecrire_texte(cellule: Cell, valeur: str) -> None:
    """Ecrit une chaine en texte, sans l'interpreter comme une formule Excel."""
    cellule.value = valeur
    cellule.data_type = "s"


def _styler_entete(feuille: Worksheet, nb_colonnes: int) -> None:
    for index in range(1, nb_colonnes + 1):
        cellule = feuille.cell(row=1, column=index)
        cellule.fill = _EN_TETE_FILL
        cellule.font = _EN_TETE_FONT
        cellule.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    feuille.freeze_panes = "A2"


def _ajuster_largeurs(feuille: Worksheet, largeurs: dict[int, int]) -> None:
    for index, largeur in largeurs.items():
        feuille.column_dimensions[get_column_letter(index)].width = largeur


# ---------------------------------------------------------------------------
# 1. suivi_factures.xlsx
# ---------------------------------------------------------------------------
def ecrire_suivi_factures(factures: list[FactureEnBase], chemin: Path | None = None) -> Path:
    """Ecrit (ou reecrit) le suivi complet des factures."""
    destination = Path(chemin) if chemin else SUIVI_XLSX
    destination.parent.mkdir(parents=True, exist_ok=True)

    classeur = Workbook()
    feuille = classeur.active
    feuille.title = "Suivi factures"

    entetes = [
        "Date",
        "Fournisseur",
        "Numéro de facture",
        "Type",
        "Montant HT",
        "TVA",
        "Montant TTC",
        "Source",
    ]
    feuille.append(entetes)
    _styler_entete(feuille, len(entetes))

    # Tri deterministe : date, puis fournisseur, puis numero.
    factures_triees = sorted(
        factures,
        key=lambda f: (f.date_facture, f.fournisseur_normalise, f.numero_facture),
    )

    for ligne, facture in enumerate(factures_triees, start=2):
        feuille.cell(row=ligne, column=1, value=_valeur_date(facture.date_facture)).number_format = _FORMAT_DATE
        _ecrire_texte(feuille.cell(row=ligne, column=2), facture.fournisseur)
        _ecrire_texte(feuille.cell(row=ligne, column=3), facture.numero_facture)
        feuille.cell(row=ligne, column=4, value=facture.type)
        feuille.cell(
            row=ligne, column=5, value=round(_montant_signe(facture, facture.montant_ht), 2)
        ).number_format = _FORMAT_EURO
        feuille.cell(
            row=ligne,
            column=6,
            value=round(_montant_signe(facture, facture.montant_tva_total), 2),
        ).number_format = _FORMAT_EURO
        feuille.cell(
            row=ligne, column=7, value=round(_montant_signe(facture, facture.montant_ttc), 2)
        ).number_format = _FORMAT_EURO
        feuille.cell(row=ligne, column=8, value=facture.source)
        for colonne in range(1, len(entetes) + 1):
            feuille.cell(row=ligne, column=colonne).border = _BORDURE
            if colonne >= 5:
                feuille.cell(row=ligne, column=colonne).alignment = Alignment(horizontal="right")

    derniere = max(len(factures_triees) + 1, 2)
    ligne_total = derniere + 1
    feuille.cell(row=ligne_total, column=1, value="TOTAL").font = _TOTAL_FONT
    for colonne in (5, 6, 7):
        lettre = get_column_letter(colonne)
        cellule = feuille.cell(row=ligne_total, column=colonne)
        cellule.value = f"=SUM({lettre}2:{lettre}{derniere})"
        cellule.font = _TOTAL_FONT
        cellule.number_format = _FORMAT_EURO

    _ajuster_largeurs(feuille, {1: 13, 2: 26, 3: 24, 4: 11, 5: 15, 6: 15, 7: 15, 8: 13})
    feuille.auto_filter.ref = f"A1:H{derniere}"

    _sauvegarder_classeur(classeur, destination)
    logger.info("Suivi des factures ecrit : %s (%d ligne(s)).", destination.name, len(factures_triees))
    return destination


# ---------------------------------------------------------------------------
# 1 bis. export de la selection « Mes factures »
# ---------------------------------------------------------------------------
_LIBELLES_STATUT_PAIEMENT = {
    "payee": "Payée",
    "en_retard": "En retard",
    "a_payer": "À payer",
    "avoir": "Avoir",
}


def ecrire_selection_factures(
    factures: list[FactureEnBase],
    pdf_presents: dict[int, bool],
    chemin: Path,
    *,
    aujourd_hui: date | None = None,
) -> Path:
    """Ecrit en Excel la selection courante de « Mes factures ».

    Les factures sont ecrites dans l'ordre recu (la liste de l'interface).
    Les montants des avoirs sont negatifs, comme dans le suivi general.
    """
    destination = Path(chemin)
    destination.parent.mkdir(parents=True, exist_ok=True)
    reference = aujourd_hui or date.today()

    classeur = Workbook()
    feuille = classeur.active
    feuille.title = "Sélection"

    entetes = [
        "Date",
        "Fournisseur",
        "Numéro de facture",
        "Type",
        "Montant HT",
        "TVA",
        "Montant TTC",
        "Date d'échéance",
        "Statut",
        "Jours de retard",
        "Date de paiement",
        "PDF",
    ]
    feuille.append(entetes)
    _styler_entete(feuille, len(entetes))
    feuille.row_dimensions[1].height = 30

    def ecrire_date(ligne: int, colonne: int, iso: str) -> None:
        valeur = _valeur_date(iso)
        cellule = feuille.cell(row=ligne, column=colonne, value=valeur)
        if isinstance(valeur, date):
            cellule.number_format = _FORMAT_DATE

    for ligne, facture in enumerate(factures, start=2):
        ecrire_date(ligne, 1, facture.date_facture)
        _ecrire_texte(feuille.cell(row=ligne, column=2), facture.fournisseur)
        _ecrire_texte(feuille.cell(row=ligne, column=3), facture.numero_facture)
        feuille.cell(row=ligne, column=4, value=facture.type)
        feuille.cell(
            row=ligne, column=5, value=round(_montant_signe(facture, facture.montant_ht), 2)
        ).number_format = _FORMAT_EURO
        feuille.cell(
            row=ligne,
            column=6,
            value=round(_montant_signe(facture, facture.montant_tva_total), 2),
        ).number_format = _FORMAT_EURO
        feuille.cell(
            row=ligne, column=7, value=round(_montant_signe(facture, facture.montant_ttc), 2)
        ).number_format = _FORMAT_EURO
        ecrire_date(ligne, 8, facture.date_echeance)
        statut = paiements.statut(facture, reference)
        feuille.cell(
            row=ligne,
            column=9,
            value=_LIBELLES_STATUT_PAIEMENT.get(statut, statut),
        )
        retard = paiements.jours_retard(facture, reference)
        feuille.cell(row=ligne, column=10, value=retard if statut == "en_retard" else None)
        ecrire_date(ligne, 11, facture.date_paiement)
        feuille.cell(
            row=ligne,
            column=12,
            value="Présent" if pdf_presents.get(facture.id, False) else "Introuvable",
        )
        for colonne in range(1, len(entetes) + 1):
            cellule = feuille.cell(row=ligne, column=colonne)
            cellule.border = _BORDURE
            if colonne in (5, 6, 7, 10):
                cellule.alignment = Alignment(horizontal="right")

    derniere = max(len(factures) + 1, 2)
    ligne_total = derniere + 1
    feuille.cell(row=ligne_total, column=1, value="TOTAL").font = _TOTAL_FONT
    for colonne in (5, 6, 7):
        lettre = get_column_letter(colonne)
        cellule = feuille.cell(
            row=ligne_total, column=colonne, value=f"=SUM({lettre}2:{lettre}{derniere})"
        )
        cellule.font = _TOTAL_FONT
        cellule.number_format = _FORMAT_EURO

    _ajuster_largeurs(
        feuille,
        {
            1: 13,
            2: 26,
            3: 22,
            4: 11,
            5: 15,
            6: 13,
            7: 15,
            8: 16,
            9: 13,
            10: 14,
            11: 16,
            12: 13,
        },
    )
    feuille.auto_filter.ref = f"A1:L{derniere}"
    _sauvegarder_classeur(classeur, destination)
    logger.info(
        "Selection de %d facture(s) exportee : %s", len(factures), destination.name
    )
    return destination


# ---------------------------------------------------------------------------
# 2. calcul_tva.xlsx
# ---------------------------------------------------------------------------
def _libelle_taux(taux: float) -> str:
    """'20' / '10' / '5.5' / '0' — utilise comme critere texte des SUMIFS."""
    return f"{taux:g}"


def ecrire_calcul_tva(base: BaseFactures, chemin: Path | None = None) -> Path:
    """Ecrit le tableau de calcul de TVA par mois et par taux, avec les fournisseurs."""
    destination = Path(chemin) if chemin else TVA_XLSX
    destination.parent.mkdir(parents=True, exist_ok=True)

    # Une ligne de detail par (facture, taux de TVA) : elle porte le nom du
    # fournisseur, pour que le tableau de TVA reste lisible mois par mois.
    lignes: list[tuple[str, str, float, float, float]] = []
    for facture in base.toutes_les_factures():
        mois_facture = facture.date_facture[:7]
        nom = facture.fournisseur.strip()
        if not facture.ventilation:
            lignes.append(
                (
                    mois_facture,
                    nom,
                    0.0,
                    _montant_signe(facture, facture.montant_ht),
                    _montant_signe(facture, facture.montant_tva_total),
                )
            )
            continue
        for ligne in facture.ventilation:
            lignes.append(
                (
                    mois_facture,
                    nom,
                    float(ligne.get("taux", 0.0)),
                    _montant_signe(facture, float(ligne.get("base_ht", 0.0))),
                    _montant_signe(facture, float(ligne.get("montant_tva", 0.0))),
                )
            )

    # Certaines factures portent un taux qui n'est pas parmi les quatre
    # courants (2,1 % pour la presse, 8,5 % pour l'hotellerie...). Chacun
    # recoit sa propre colonne : sinon sa base et sa TVA manqueraient aux
    # totaux du mois, et la TVA deductible serait sous-estimee.
    taux_colonnes = sorted(
        {round(float(taux), 2) for taux in TAUX_TVA_SUPPORTES}
        | {round(float(ligne[2]), 2) for ligne in lignes},
        reverse=True,
    )

    mois: list[str] = sorted({ligne[0] for ligne in lignes})
    # Fournisseurs de chaque mois, sans doublon et par ordre alphabetique.
    fournisseurs_mois: dict[str, dict[str, str]] = {}
    for mois_ligne, nom, _taux, _base_ht, _tva in lignes:
        fournisseurs_mois.setdefault(mois_ligne, {}).setdefault(nom.casefold(), nom)

    classeur = Workbook()

    # -- Feuille de detail --------------------------------------------------
    detail = classeur.active
    detail.title = "Detail"
    entetes_detail = ["Mois", "Fournisseurs", "Taux", "Base HT", "TVA"]
    detail.append(entetes_detail)
    _styler_entete(detail, len(entetes_detail))

    lignes_triees = sorted(lignes, key=lambda ligne: (ligne[0], ligne[1].casefold(), ligne[2]))
    for index, (mois_ligne, nom, taux, base_ht, montant_tva) in enumerate(lignes_triees, start=2):
        detail.cell(row=index, column=1, value=mois_ligne)
        detail.cell(row=index, column=2, value=nom)
        # Le taux est ecrit en texte ("5.5") pour que le critere SUMIFS reste
        # une egalite exacte, sans arrondi flottant.
        detail.cell(row=index, column=3, value=_libelle_taux(taux))
        detail.cell(row=index, column=4, value=round(base_ht, 2)).number_format = _FORMAT_EURO
        detail.cell(row=index, column=5, value=round(montant_tva, 2)).number_format = _FORMAT_EURO

    # Le classeur etant reconstruit a chaque execution, la plage des formules
    # s'arrete exactement aux lignes reelles : aucun tableau geant de lignes
    # vides a l'ouverture (Numbers etire un tableau a sa plage referencee).
    derniere_detail = max(len(lignes_triees) + 1, 2)
    _ajuster_largeurs(detail, {1: 12, 2: 30, 3: 9, 4: 16, 5: 16})

    # -- Feuille de calcul --------------------------------------------------
    calcul = classeur.create_sheet("Calcul TVA")
    entetes = ["Mois", "Fournisseurs"]
    for taux in taux_colonnes:
        entetes.extend([f"Base {_libelle_taux(taux)} %", f"TVA {_libelle_taux(taux)} %"])
    entetes.extend(["Total Base HT", "Total TVA", "Total TTC"])
    calcul.append(entetes)
    _styler_entete(calcul, len(entetes))

    premiere_colonne_taux = 3  # 1 = mois, 2 = fournisseurs
    for index_mois, mois_courant in enumerate(mois, start=2):
        calcul.cell(row=index_mois, column=1, value=mois_courant)
        noms = fournisseurs_mois.get(mois_courant, {})
        calcul.cell(row=index_mois, column=2, value=" · ".join(sorted(noms.values())))
        for position, taux in enumerate(taux_colonnes):
            colonne_base = premiere_colonne_taux + position * 2
            colonne_tva = colonne_base + 1
            critere_taux = f'"{_libelle_taux(taux)}"'
            for colonne, colonne_source in ((colonne_base, "D"), (colonne_tva, "E")):
                plage = f"Detail!${colonne_source}$2:${colonne_source}${derniere_detail}"
                formule = (
                    f"=SUMIFS({plage},Detail!$A$2:$A${derniere_detail},$A{index_mois},"
                    f"Detail!$C$2:$C${derniere_detail},{critere_taux})"
                )
                cellule = calcul.cell(row=index_mois, column=colonne, value=formule)
                cellule.number_format = _FORMAT_EURO

    # Totaux par ligne de mois.
    total_base_col = premiere_colonne_taux + len(taux_colonnes) * 2
    total_tva_col = total_base_col + 1
    total_ttc_col = total_base_col + 2
    if mois:
        premiere_ligne, derniere_ligne = 2, len(mois) + 1
        ligne_totaux = len(mois) + 2
    else:
        # Aucune facture : la ligne TOTAL descend d'une ligne, sinon ses
        # formules feraient reference a elles-memes (erreur de reference
        # circulaire dans Excel, visible apres une remise a zero).
        premiere_ligne, derniere_ligne = 2, 2
        ligne_totaux = 3

    for index_mois in range(2, len(mois) + 2):
        colonnes_base = [
            get_column_letter(premiere_colonne_taux + position * 2)
            for position in range(len(taux_colonnes))
        ]
        colonnes_tva = [
            get_column_letter(premiere_colonne_taux + 1 + position * 2)
            for position in range(len(taux_colonnes))
        ]
        formule_base = "=SUM(" + ",".join(f"{c}{index_mois}" for c in colonnes_base) + ")"
        formule_tva = "=SUM(" + ",".join(f"{c}{index_mois}" for c in colonnes_tva) + ")"
        calcul.cell(row=index_mois, column=total_base_col, value=formule_base).number_format = _FORMAT_EURO
        calcul.cell(row=index_mois, column=total_tva_col, value=formule_tva).number_format = _FORMAT_EURO
        calcul.cell(
            row=index_mois,
            column=total_ttc_col,
            value=f"={get_column_letter(total_base_col)}{index_mois}+{get_column_letter(total_tva_col)}{index_mois}",
        ).number_format = _FORMAT_EURO

    calcul.cell(row=ligne_totaux, column=1, value="TOTAL").font = _TOTAL_FONT
    for colonne in range(premiere_colonne_taux, total_ttc_col + 1):
        lettre = get_column_letter(colonne)
        cellule = calcul.cell(
            row=ligne_totaux, column=colonne, value=f"=SUM({lettre}{premiere_ligne}:{lettre}{derniere_ligne})"
        )
        cellule.font = _TOTAL_FONT
        cellule.number_format = _FORMAT_EURO

    _ajuster_largeurs(
        calcul,
        {
            1: 12,
            2: 30,
            **{colonne: 14 for colonne in range(premiere_colonne_taux, total_ttc_col + 1)},
        },
    )
    calcul.freeze_panes = "C2"

    _sauvegarder_classeur(classeur, destination)
    logger.info("Tableau de TVA ecrit : %s (%d mois).", destination.name, len(mois))
    return destination


# ---------------------------------------------------------------------------
# Point d'entree
# ---------------------------------------------------------------------------
def synchroniser(
    base: BaseFactures | None = None,
    chemin_suivi: Path | None = None,
    chemin_tva: Path | None = None,
) -> tuple[Path, Path]:
    """Reecrit les deux classeurs a partir de l'etat courant de la base."""
    base = base or BaseFactures()
    factures = base.toutes_les_factures()
    return ecrire_suivi_factures(factures, chemin_suivi), ecrire_calcul_tva(base, chemin_tva)
