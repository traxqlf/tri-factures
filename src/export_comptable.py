"""Dossier pret pour le comptable (AGIRIS / ISACOMPTA).

A chaque tri, l'application recopie dans un seul dossier tout ce dont le
cabinet comptable a besoin, sans aucune manipulation de l'utilisateur :

- `ecritures_fec.txt` : les ecritures d'achats au format FEC, la norme
  francaise que tout logiciel comptable sait relire (ISACOMPTA l'accepte par
  son « interface FEC universelle ») ;
- `ecritures.csv` : les memes ecritures, lisibles telles quelles dans Excel ;
- `suivi_factures.xlsx` et `calcul_tva.xlsx` : copies des deux tableaux ;
- `factures/AAAA-MM/` : copie des PDF, un dossier par mois ;
- `MANIFESTE.json` : date, nombre de factures, totaux et empreinte SHA-256
  de chaque fichier ;
- `LISEZ-MOI.txt` : ce que contient le dossier et quoi en faire.

Les ecritures sont produites a partir de la base : chaque facture donne trois
lignes (la charge hors taxes, la TVA, le fournisseur en toutes taxes). Un avoir
inverse debit et credit, avec des montants toujours positifs.

Le dossier complet est construit dans un temporaire, compare a la base (FEC,
CSV, classeurs, PDF), puis substitue a l'ancien en une seule operation. Un
ecart ou une interruption laisse l'ancien dossier intact et remonte un
avertissement visible dans l'interface.
"""

from __future__ import annotations

import csv
import errno
import json
import logging
import os
import re
import shutil
import tempfile
import unicodedata
import uuid
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Iterable, cast

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from src import ecriture_atomique, fichiers, verification_pdf
from src.config import TAUX_TVA_SUPPORTES, Chemins
from src.database import BaseFactures, FactureEnBase
from src.tva import compte_tva, verifier_facture

logger = logging.getLogger(__name__)


def _detail_erreur(exc: BaseException) -> str:
    """Traduit les pannes courantes en message clair pour l'utilisateur."""
    texte = str(exc).strip()
    code = getattr(exc, "errno", None)
    if code == errno.ENOSPC:
        return f"Le disque est plein ({texte})" if texte else "Le disque est plein"
    if isinstance(exc, PermissionError) or code in (errno.EACCES, errno.EPERM):
        message = "Un fichier est ouvert ou protégé ; fermez Excel puis relancez le tri"
        return f"{message} ({texte})" if texte else message
    return texte or exc.__class__.__name__


# ---------------------------------------------------------------------------
# Plan comptable utilise
# ---------------------------------------------------------------------------
JOURNAL_CODE = "ACH"
JOURNAL_LIBELLE = "Achats"
MANIFESTE = "MANIFESTE.json"

COMPTE_FOURNISSEUR = "401000"
COMPTE_FOURNISSEUR_LIBELLE = "Fournisseurs"

COMPTE_ACHAT = "606300"
COMPTE_ACHAT_LIBELLE = "Achats non stockes de matieres et fournitures"

#: En-tete officiel du fichier FEC (fichier des ecritures comptables).
COLONNES_CSV = [
    "Journal",
    "Date",
    "Numero",
    "Compte",
    "Libelle du compte",
    "Compte auxiliaire",
    "Libelle",
    "Debit",
    "Credit",
]

COLONNES_FEC = [
    "JournalCode",
    "JournalLib",
    "EcritureNum",
    "EcritureDate",
    "CompteNum",
    "CompteLib",
    "CompAuxNum",
    "CompAuxLib",
    "PieceRef",
    "PieceDate",
    "EcritureLib",
    "Debit",
    "Credit",
    "EcritureLet",
    "DateLet",
    "ValidDate",
    "Montantdevise",
    "Idevise",
]

COLONNES_SUIVI = [
    "Date",
    "Fournisseur",
    "Numéro de facture",
    "Type",
    "Montant HT",
    "TVA",
    "Montant TTC",
    "Source",
]

COLONNES_DETAIL_TVA = ["Mois", "Fournisseurs", "Taux", "Base HT", "TVA"]


@dataclass(frozen=True)
class LigneEcriture:
    """Une ligne d'ecriture comptable, prete a etre ecrite."""

    numero: str
    date: str  # AAAA-MM-JJ
    compte: str
    compte_libelle: str
    auxiliaire: str
    auxiliaire_libelle: str
    piece: str
    libelle: str
    debit: float
    credit: float


# ---------------------------------------------------------------------------
# Construction des ecritures
# ---------------------------------------------------------------------------
def _code_auxiliaire(fournisseur_normalise: str) -> str:
    """Code court et stable pour le compte fournisseur (sans espace ni accent)."""
    decompose = unicodedata.normalize("NFKD", str(fournisseur_normalise or ""))
    sans_accent = "".join(c for c in decompose if not unicodedata.combining(c))
    return re.sub(r"[^A-Z0-9]", "", sans_accent.upper())[:13] or "FOURNISSEUR"


def _libelle(facture: FactureEnBase) -> str:
    texte = f"{facture.fournisseur} {facture.numero_facture}".strip()
    return " ".join(texte.split())


def ecritures_des_factures(factures: Iterable[FactureEnBase]) -> list[LigneEcriture]:
    """Trois lignes par facture : charge HT, TVA, fournisseur TTC.

    Les avoirs sont ecrits en inversant debit et credit, sans montant negatif.
    """
    lignes: list[LigneEcriture] = []
    for index, facture in enumerate(factures, start=1):
        # Meme controle complet que le pipeline.
        verifier_facture(
            facture.montant_ht,
            facture.montant_tva_total,
            facture.montant_ttc,
            facture.ventilation,
        )
        numero = f"{index:05d}"
        date = facture.date_facture
        avoir = facture.type == "AVOIR"
        code = _code_auxiliaire(facture.fournisseur_normalise)
        libelle = _libelle(facture)

        def ligne(
            compte: str,
            libelle_compte: str,
            montant: float,
            credit: bool = False,
            auxiliaire: str = "",
            auxiliaire_libelle: str = "",
        ) -> LigneEcriture:
            montant = abs(round(float(montant), 2))
            return LigneEcriture(
                numero=numero,
                date=date,
                compte=compte,
                compte_libelle=libelle_compte,
                auxiliaire=auxiliaire,
                auxiliaire_libelle=auxiliaire_libelle,
                piece=facture.numero_facture,
                libelle=libelle,
                debit=0.0 if credit else montant,
                credit=montant if credit else 0.0,
            )

        lignes.append(
            ligne(COMPTE_ACHAT, COMPTE_ACHAT_LIBELLE, facture.montant_ht, credit=avoir)
        )

        ventilation = facture.ventilation or [
            {
                "taux": 0.0,
                "base_ht": facture.montant_ht,
                "montant_tva": 0.0,
            }
        ]
        total_tva = 0.0
        for detail in ventilation:
            montant_tva = round(abs(float(detail.get("montant_tva", 0.0) or 0.0)), 2)
            if montant_tva == 0:
                continue
            taux = float(detail.get("taux", 0.0) or 0.0)
            # Le validateur a deja refuse un taux non nul sans compte.
            compte = cast(str, compte_tva(taux))
            lignes.append(
                ligne(compte, f"TVA deductible {taux:g} %", montant_tva, credit=avoir)
            )
            total_tva += montant_tva

        # Le fournisseur recoit exactement la somme des lignes postees, ce qui
        # absorbe l'ecart d'arrondi d'un centime tolere sur la facture.
        total_facture = round(abs(facture.montant_ht) + total_tva, 2)
        lignes.append(
            ligne(
                COMPTE_FOURNISSEUR,
                COMPTE_FOURNISSEUR_LIBELLE,
                total_facture,
                credit=not avoir,
                auxiliaire=code,
                auxiliaire_libelle=facture.fournisseur,
            )
        )
    return lignes


# ---------------------------------------------------------------------------
# Ecriture des fichiers
# ---------------------------------------------------------------------------
def _montant(valeur: float) -> str:
    """Montant au format francais (virgule decimale), vide si nul."""
    if not valeur:
        return ""
    return f"{abs(valeur):.2f}".replace(".", ",")


def _date_fec(date_iso: str) -> str:
    """AAAA-MM-JJ -> AAAAMMJJ."""
    return date_iso.replace("-", "")[:8]


def ecrire_fec(lignes: Iterable[LigneEcriture], chemin: Path) -> Path:
    """Ecrit le fichier FEC (colonnes officielles, tabulations)."""
    chemin = Path(chemin)
    with ecriture_atomique.fichier_temporaire(chemin) as temporaire:
        with temporaire.open("w", encoding="utf-8", newline="") as flux:
            ecrivain = csv.writer(flux, delimiter="\t", lineterminator="\n")
            ecrivain.writerow(COLONNES_FEC)
            for ligne in lignes:
                ecrivain.writerow(
                    [
                        JOURNAL_CODE,
                        JOURNAL_LIBELLE,
                        ligne.numero,
                        _date_fec(ligne.date),
                        ligne.compte,
                        ligne.compte_libelle,
                        ligne.auxiliaire,
                        ligne.auxiliaire_libelle,
                        ligne.piece,
                        _date_fec(ligne.date),
                        ligne.libelle,
                        _montant(ligne.debit),
                        _montant(ligne.credit),
                        "",
                        "",
                        "",
                        "",
                        "",
                    ]
                )
            flux.flush()
            os.fsync(flux.fileno())
        os.replace(temporaire, chemin)
    return chemin


def ecrire_csv(lignes: Iterable[LigneEcriture], chemin: Path) -> Path:
    """Ecrit les memes ecritures dans un CSV lisible par Excel (point-virgule)."""
    chemin = Path(chemin)
    with ecriture_atomique.fichier_temporaire(chemin) as temporaire:
        with temporaire.open("w", encoding="utf-8-sig", newline="") as flux:
            ecrivain = csv.writer(flux, delimiter=";", lineterminator="\n")
            ecrivain.writerow(COLONNES_CSV)
            for ligne in lignes:
                ecrivain.writerow(
                    [
                        JOURNAL_CODE,
                        ligne.date,
                        ligne.numero,
                        ligne.compte,
                        ligne.compte_libelle,
                        ligne.auxiliaire,
                        ligne.libelle,
                        _montant(ligne.debit),
                        _montant(ligne.credit),
                    ]
                )
            flux.flush()
            os.fsync(flux.fileno())
        os.replace(temporaire, chemin)
    return chemin


def _relatif_pdf(facture: FactureEnBase, source: Path) -> Path:
    """Chemin d'une copie PDF, relatif au dossier comptable."""
    return Path("factures") / facture.date_facture[:7] / source.name


def _copier_pdf(
    factures: Iterable[FactureEnBase], chemins: Chemins, dossier: Path
) -> tuple[int, list[str]]:
    """Copie les PDF dans <dossier>/factures/AAAA-MM/.

    Returns:
        (nombre de copies, avertissements pour les PDF non copiables)
    """
    copies = 0
    avertissements: list[str] = []
    for facture in factures:
        if not str(facture.fichier_archive or "").strip():
            continue
        source = fichiers.resoudre_archive(facture.fichier_archive, chemins.archives)
        if source is None or not source.is_file():
            logger.debug("PDF introuvable pour la copie comptable : %s", source)
            avertissements.append(
                f"Le PDF de la facture « {facture.numero_facture} » est introuvable "
                "dans le dossier de rangement."
            )
            continue
        problemes = verification_pdf.verifier_pdf(
            source,
            empreinte=facture.sha256,
            xml_facturx=verification_pdf.facturx_attendu(facture),
        )
        if problemes:
            logger.warning(
                "PDF archive non conforme (%s) : %s",
                source,
                " ; ".join(problemes),
            )
            avertissements.append(
                f"Le PDF « {source.name} » n'a pas été copié dans le dossier "
                "comptable : " + " ; ".join(problemes) + "."
            )
            continue
        cible = dossier / _relatif_pdf(facture, source)
        cible_dossier = cible.parent
        try:
            cible_dossier.mkdir(parents=True, exist_ok=True)
            if cible.exists():
                if source.stat().st_mtime <= cible.stat().st_mtime:
                    continue
            ecriture_atomique.copier_fichier(source, cible)
            copies += 1
        except OSError as exc:
            logger.warning("Copie impossible de %s : %s", source, exc)
            avertissements.append(
                f"Le PDF « {source.name} » n'a pas pu être copié dans le dossier "
                f"comptable : {_detail_erreur(exc)}."
            )
    return copies, avertissements


def _avertissements_sans_pdf(factures: Iterable[FactureEnBase]) -> list[str]:
    """Signale les factures comptabilisees sans PDF archive."""
    sans_archive = [
        facture
        for facture in factures
        if not str(facture.fichier_archive or "").strip()
    ]
    if not sans_archive:
        return []
    exemples = ", ".join(
        f"« {facture.numero_facture or 'sans numéro'} » ({facture.fournisseur})"
        for facture in sans_archive[:5]
    )
    reste = f" et {len(sans_archive) - 5} autre(s)" if len(sans_archive) > 5 else ""
    return [
        f"{len(sans_archive)} facture(s) sans PDF archivé : {exemples}{reste}. "
        "Elles sont comptabilisées sans justificatif PDF."
    ]


def _nettoyer_copies_orphelines(
    factures: Iterable[FactureEnBase], chemins: Chemins, dossier: Path
) -> tuple[int, list[str]]:
    """Retire les PDF du dossier comptable qui ne sont plus dans la base.

    Returns:
        (nombre supprime, avertissements pour les copies non supprimables)
    """
    attendus: set[Path] = set()
    avertissements: list[str] = []
    for facture in factures:
        if not facture.fichier_archive:
            continue
        source = fichiers.resoudre_archive(facture.fichier_archive, chemins.archives)
        if source is None or not source.is_file():
            # Le PDF d'origine manque : la copie du comptable est peut-etre
            # la seule restante. On la conserve au lieu de la traiter comme
            # un orphelin.
            nom = Path(facture.fichier_archive).name
            if nom:
                attendus.add(_relatif_pdf(facture, Path(nom)))
            continue
        attendus.add(_relatif_pdf(facture, source))

    racine = dossier / "factures"
    if not racine.is_dir():
        return 0, []
    supprimes = 0
    for pdf in sorted(racine.rglob("*.pdf")):
        try:
            relatif = pdf.relative_to(dossier)
        except ValueError:
            continue
        if relatif in attendus:
            continue
        try:
            pdf.unlink()
            supprimes += 1
        except OSError as exc:
            logger.warning("Copie orpheline non supprimee (%s) : %s", relatif, exc)
            avertissements.append(
                f"Une ancienne copie de PDF n'a pas pu être supprimée ({relatif.name})."
            )
    for mois in sorted(racine.iterdir(), reverse=True):
        if mois.is_dir() and not any(mois.iterdir()):
            try:
                mois.rmdir()
            except OSError:
                pass
    return supprimes, avertissements


def _lire_moi(dossier: Path, nb_factures: int, nb_pdf: int) -> str:
    return "\n".join(
        [
            "DOSSIER PRET POUR VOTRE COMPTABLE",
            "",
            f"Mis a jour le {date.today().strftime('%d/%m/%Y')}"
            f" - {nb_factures} facture(s) au total.",
            "",
            "Ce que contient ce dossier :",
            "",
            "1. ecritures_fec.txt",
            "   Les ecritures d'achats au format FEC (le format francais que",
            "   tous les logiciels comptables savent importer, y compris",
            "   ISACOMPTA d'AGIRIS, par son « interface FEC universelle »).",
            "   Ce fichier ne contient pas les ventes : ce n'est pas un FEC complet.",
            "",
            "2. ecritures.csv",
            "   Les memes ecritures, ouvertes dans Excel d'un double-clic, pour un",
            "   simple copier-coller si l'import du fichier FEC n'est pas utilise.",
            "",
            "3. suivi_factures.xlsx et calcul_tva.xlsx",
            "   Les deux tableaux de l'annee : liste des factures et TVA mois par",
            "   mois.",
            "",
            "4. factures/",
            "   Une copie de chaque facture PDF, rangee dans un dossier par mois",
            "   (par exemple factures/2024-01/). Le nom du fichier donne la date,",
            "   le fournisseur et le numero de facture.",
            "",
            "5. MANIFESTE.json",
            "   La liste de controle : date, nombre de factures, totaux et",
            "   empreinte SHA-256 de chaque fichier. Elle permet de verifier que",
            "   le dossier est complet et non modifie.",
            "",
            f"Nombre de PDF presents : {nb_pdf}.",
            "",
            "Les numeros de comptes utilises sont 401000 (fournisseurs),",
            "606300 (achats) et 445660 a 445663 (TVA deductible, un compte par",
            "taux : 20 %, 10 %, 5,5 % et 2,1 %).",
            "Si votre cabinet travaille avec d'autres comptes, ils se changent en",
            "une ligne dans le logiciel : demandez-le a votre conseiller.",
            "",
        ]
    )


def _date_iso(valeur: object) -> str:
    """Ramene une cellule de date Excel au format AAAA-MM-JJ."""
    if isinstance(valeur, datetime):
        return valeur.date().isoformat()
    if isinstance(valeur, date):
        return valeur.isoformat()
    return str(valeur or "")


def _sha256(chemin: Path) -> str:
    return verification_pdf.sha256(chemin)


def _montant_signe(facture: FactureEnBase, montant: float) -> float:
    if facture.type == "AVOIR":
        return -abs(float(montant))
    return float(montant)


def _totaux(
    factures: list[FactureEnBase], lignes: list[LigneEcriture]
) -> dict[str, float]:
    return {
        "montant_ht": round(
            sum(_montant_signe(facture, facture.montant_ht) for facture in factures),
            2,
        ),
        "montant_tva": round(
            sum(
                _montant_signe(facture, facture.montant_tva_total)
                for facture in factures
            ),
            2,
        ),
        "montant_ttc": round(
            sum(_montant_signe(facture, facture.montant_ttc) for facture in factures),
            2,
        ),
        "debit": round(sum(ligne.debit for ligne in lignes), 2),
        "credit": round(sum(ligne.credit for ligne in lignes), 2),
    }


def _fichiers_manifeste(dossier: Path) -> list[dict[str, object]]:
    fichiers: list[dict[str, object]] = []
    for chemin in sorted(dossier.rglob("*")):
        if not chemin.is_file() or chemin == dossier / MANIFESTE:
            continue
        fichiers.append(
            {
                "chemin": chemin.relative_to(dossier).as_posix(),
                "taille": chemin.stat().st_size,
                "sha256": _sha256(chemin),
            }
        )
    return fichiers


def _ecrire_manifeste(
    dossier: Path, factures: list[FactureEnBase], lignes: list[LigneEcriture]
) -> None:
    manifeste: dict[str, object] = {
        "date": datetime.now().astimezone().isoformat(timespec="seconds"),
        "factures": len(factures),
        "totaux": _totaux(factures, lignes),
        "fichiers": _fichiers_manifeste(dossier),
    }
    ecriture_atomique.ecrire_texte(
        dossier / MANIFESTE,
        json.dumps(manifeste, ensure_ascii=False, indent=2) + "\n",
    )


def _verifier_manifeste(
    dossier: Path, factures: list[FactureEnBase], lignes: list[LigneEcriture]
) -> list[str]:
    chemin = dossier / MANIFESTE
    if not chemin.is_file():
        return [f"{MANIFESTE} absent"]
    try:
        contenu = json.loads(chemin.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        return [f"{MANIFESTE} illisible : {exc}"]
    if not isinstance(contenu, dict):
        return [f"{MANIFESTE} : objet attendu"]

    anomalies: list[str] = []
    date_export = contenu.get("date")
    if not isinstance(date_export, str) or not date_export:
        anomalies.append(f"{MANIFESTE} : date absente")
    else:
        try:
            datetime.fromisoformat(date_export)
        except ValueError:
            anomalies.append(f"{MANIFESTE} : date invalide")
    if contenu.get("factures") != len(factures):
        anomalies.append(
            f"{MANIFESTE} : {contenu.get('factures')} facture(s) au lieu de {len(factures)}"
        )

    totaux = contenu.get("totaux")
    if not isinstance(totaux, dict):
        anomalies.append(f"{MANIFESTE} : totaux absents")
    else:
        for cle, attendu in _totaux(factures, lignes).items():
            try:
                ecart = abs(float(str(totaux.get(cle))) - attendu)
            except (TypeError, ValueError):
                anomalies.append(f"{MANIFESTE} : total {cle} invalide")
                continue
            if ecart > 0.01:
                anomalies.append(f"{MANIFESTE} : total {cle} différent")

    fichiers = contenu.get("fichiers")
    if not isinstance(fichiers, list):
        anomalies.append(f"{MANIFESTE} : liste de fichiers absente")
        return anomalies
    try:
        attendus = {
            str(entree["chemin"]): entree for entree in _fichiers_manifeste(dossier)
        }
    except OSError as exc:
        anomalies.append(f"{MANIFESTE} : fichiers illisibles ({exc})")
        return anomalies

    vus: dict[str, dict[str, object]] = {}
    for entree in fichiers:
        if not isinstance(entree, dict):
            anomalies.append(f"{MANIFESTE} : entrée de fichier invalide")
            continue
        relatif = entree.get("chemin")
        empreinte = entree.get("sha256")
        taille = entree.get("taille")
        if (
            not isinstance(relatif, str)
            or not relatif
            or not isinstance(empreinte, str)
            or not isinstance(taille, int)
        ):
            anomalies.append(f"{MANIFESTE} : entrée de fichier incomplète")
            continue
        vus[relatif] = entree

    for relatif in sorted(set(attendus) - set(vus)):
        anomalies.append(f"{MANIFESTE} : fichier non inscrit ({relatif})")
    for relatif in sorted(set(vus) - set(attendus)):
        anomalies.append(f"{MANIFESTE} : fichier absent ({relatif})")
    for relatif in sorted(set(attendus) & set(vus)):
        attendu_fichier = attendus[relatif]
        vu = vus[relatif]
        if vu.get("sha256") != attendu_fichier.get("sha256"):
            anomalies.append(f"{MANIFESTE} : empreinte différente ({relatif})")
        if vu.get("taille") != attendu_fichier.get("taille"):
            anomalies.append(f"{MANIFESTE} : taille différente ({relatif})")
    return anomalies


def _verifier_fec(chemin: Path, lignes: list[LigneEcriture]) -> list[str]:
    if not chemin.is_file():
        return ["FEC absent"]
    try:
        with chemin.open(encoding="utf-8", newline="") as flux:
            lecteur = csv.reader(flux, delimiter="\t")
            entete = next(lecteur, [])
            rangees = list(lecteur)
    except (OSError, csv.Error) as exc:
        return [f"FEC illisible : {exc}"]

    anomalies: list[str] = []
    if entete != COLONNES_FEC:
        anomalies.append("FEC : en-tête inattendu")
    if len(rangees) != len(lignes):
        anomalies.append(f"FEC : {len(rangees)} ligne(s) au lieu de {len(lignes)}")
    for index, (attendu, rangee) in enumerate(zip(lignes, rangees), start=2):
        if len(rangee) != len(COLONNES_FEC):
            anomalies.append(f"FEC ligne {index} : nombre de colonnes inattendu")
            continue
        attendu_rangee = [
            JOURNAL_CODE,
            JOURNAL_LIBELLE,
            attendu.numero,
            _date_fec(attendu.date),
            attendu.compte,
            attendu.compte_libelle,
            attendu.auxiliaire,
            attendu.auxiliaire_libelle,
            attendu.piece,
            _date_fec(attendu.date),
            attendu.libelle,
            _montant(attendu.debit),
            _montant(attendu.credit),
            "",
            "",
            "",
            "",
            "",
        ]
        if rangee != attendu_rangee:
            anomalies.append(f"FEC ligne {index} : contenu différent de la base")
    return anomalies


def _verifier_csv(chemin: Path, lignes: list[LigneEcriture]) -> list[str]:
    if not chemin.is_file():
        return ["CSV absent"]
    try:
        with chemin.open(encoding="utf-8-sig", newline="") as flux:
            lecteur = csv.reader(flux, delimiter=";")
            entete = next(lecteur, [])
            rangees = list(lecteur)
    except (OSError, csv.Error) as exc:
        return [f"CSV illisible : {exc}"]

    anomalies: list[str] = []
    if entete != COLONNES_CSV:
        anomalies.append("CSV : en-tête inattendu")
    if len(rangees) != len(lignes):
        anomalies.append(f"CSV : {len(rangees)} ligne(s) au lieu de {len(lignes)}")
    for index, (attendu, rangee) in enumerate(zip(lignes, rangees), start=2):
        if len(rangee) != len(COLONNES_CSV):
            anomalies.append(f"CSV ligne {index} : nombre de colonnes inattendu")
            continue
        attendu_rangee = [
            JOURNAL_CODE,
            attendu.date,
            attendu.numero,
            attendu.compte,
            attendu.compte_libelle,
            attendu.auxiliaire,
            attendu.libelle,
            _montant(attendu.debit),
            _montant(attendu.credit),
        ]
        if rangee != attendu_rangee:
            anomalies.append(f"CSV ligne {index} : contenu différent de la base")
    return anomalies


def _verifier_suivi(chemin: Path, factures: list[FactureEnBase]) -> list[str]:
    if not chemin.is_file():
        return ["Suivi Excel absent"]
    try:
        classeur = load_workbook(chemin, data_only=False)
    except Exception as exc:
        return [f"Suivi Excel illisible : {exc}"]
    if "Suivi factures" not in classeur.sheetnames:
        return ["Suivi Excel : feuille 'Suivi factures' absente"]

    feuille = classeur["Suivi factures"]
    rangees = [
        rangee
        for rangee in feuille.iter_rows(min_row=2, max_col=8, values_only=True)
        if rangee[0] and rangee[0] != "TOTAL"
    ]
    attendues = sorted(
        factures,
        key=lambda facture: (
            facture.date_facture,
            facture.fournisseur_normalise,
            facture.numero_facture,
        ),
    )
    anomalies: list[str] = []
    entete = next(
        feuille.iter_rows(min_row=1, max_row=1, max_col=8, values_only=True),
        (),
    )
    if list(entete) != COLONNES_SUIVI:
        anomalies.append("Suivi Excel : en-tête inattendu")
    if len(rangees) != len(attendues):
        anomalies.append(
            f"Suivi Excel : {len(rangees)} ligne(s) au lieu de {len(attendues)}"
        )
    for index, (facture, rangee) in enumerate(zip(attendues, rangees), start=2):
        if _date_iso(rangee[0]) != facture.date_facture:
            anomalies.append(f"Suivi Excel ligne {index} : date différente")
        if str(rangee[1] or "") != facture.fournisseur:
            anomalies.append(f"Suivi Excel ligne {index} : fournisseur différent")
        if str(rangee[2] or "") != facture.numero_facture:
            anomalies.append(f"Suivi Excel ligne {index} : numéro différent")
        if str(rangee[3] or "") != facture.type:
            anomalies.append(f"Suivi Excel ligne {index} : type différent")
        for colonne, montant in (
            (4, facture.montant_ht),
            (5, facture.montant_tva_total),
            (6, facture.montant_ttc),
        ):
            attendu = round(_montant_signe(facture, montant), 2)
            if abs(float(rangee[colonne] or 0.0) - attendu) > 0.001:
                anomalies.append(f"Suivi Excel ligne {index} : montant différent")
        if str(rangee[7] or "") != facture.source:
            anomalies.append(f"Suivi Excel ligne {index} : source différente")
    return anomalies


def _libelle_taux(taux: float) -> str:
    return f"{taux:g}"


def _taux_colonnes(factures: list[FactureEnBase]) -> list[float]:
    taux = {round(float(valeur), 2) for valeur in TAUX_TVA_SUPPORTES}
    for facture in factures:
        if not facture.ventilation:
            taux.add(0.0)
            continue
        for ligne in facture.ventilation:
            taux.add(round(float(ligne.get("taux", 0.0)), 2))
    return sorted(taux, reverse=True)


def _verifier_tva(chemin: Path, factures: list[FactureEnBase]) -> list[str]:
    if not chemin.is_file():
        return ["Calcul TVA absent"]
    try:
        classeur = load_workbook(chemin, data_only=False)
    except Exception as exc:
        return [f"Calcul TVA illisible : {exc}"]
    if "Detail" not in classeur.sheetnames:
        return ["Calcul TVA : feuille 'Detail' absente"]

    anomalies: list[str] = []
    feuille = classeur["Detail"]
    entete_detail = next(
        feuille.iter_rows(min_row=1, max_row=1, max_col=5, values_only=True),
        (),
    )
    if list(entete_detail) != COLONNES_DETAIL_TVA:
        anomalies.append("Calcul TVA : en-tête du détail inattendu")
    rangees = [
        rangee
        for rangee in feuille.iter_rows(min_row=2, max_col=5, values_only=True)
        if rangee[0]
    ]
    attendues: list[tuple[str, str, float, float, float]] = []
    for facture in factures:
        mois = facture.date_facture[:7]
        nom = facture.fournisseur.strip()
        if not facture.ventilation:
            attendues.append(
                (
                    mois,
                    nom,
                    0.0,
                    _montant_signe(facture, facture.montant_ht),
                    _montant_signe(facture, facture.montant_tva_total),
                )
            )
            continue
        for ligne in facture.ventilation:
            attendues.append(
                (
                    mois,
                    nom,
                    round(float(ligne.get("taux", 0.0)), 2),
                    _montant_signe(facture, float(ligne.get("base_ht", 0.0))),
                    _montant_signe(facture, float(ligne.get("montant_tva", 0.0))),
                )
            )

    attendues.sort(key=lambda ligne: (ligne[0], ligne[1].casefold(), ligne[2]))
    if len(rangees) != len(attendues):
        anomalies.append(
            f"Calcul TVA : {len(rangees)} ligne(s) au lieu de {len(attendues)}"
        )
    for index, (attendu, rangee) in enumerate(zip(attendues, rangees), start=2):
        if str(rangee[0] or "") != attendu[0]:
            anomalies.append(f"Calcul TVA ligne {index} : mois différent")
        if str(rangee[1] or "").strip() != attendu[1]:
            anomalies.append(f"Calcul TVA ligne {index} : fournisseur différent")
        if abs(float(rangee[2] or 0.0) - attendu[2]) > 0.001:
            anomalies.append(f"Calcul TVA ligne {index} : taux différent")
        if abs(float(rangee[3] or 0.0) - attendu[3]) > 0.01:
            anomalies.append(f"Calcul TVA ligne {index} : base différente")
        if abs(float(rangee[4] or 0.0) - attendu[4]) > 0.01:
            anomalies.append(f"Calcul TVA ligne {index} : TVA différente")

    if "Calcul TVA" not in classeur.sheetnames:
        anomalies.append("Calcul TVA : feuille 'Calcul TVA' absente")
        return anomalies

    calcul = classeur["Calcul TVA"]
    taux = _taux_colonnes(factures)
    entetes_calcul = ["Mois", "Fournisseurs"]
    for valeur in taux:
        entetes_calcul.extend(
            [f"Base {_libelle_taux(valeur)} %", f"TVA {_libelle_taux(valeur)} %"]
        )
    entetes_calcul.extend(["Total Base HT", "Total TVA", "Total TTC"])
    entete_calcul = next(
        calcul.iter_rows(
            min_row=1, max_row=1, max_col=len(entetes_calcul), values_only=True
        ),
        (),
    )
    if list(entete_calcul) != entetes_calcul:
        anomalies.append("Calcul TVA : en-tête du tableau inattendu")

    mois_attendus = sorted({facture.date_facture[:7] for facture in factures})
    rangees_calcul = [
        rangee
        for rangee in calcul.iter_rows(
            min_row=2, max_col=len(entetes_calcul), values_only=True
        )
        if rangee[0] and rangee[0] != "TOTAL"
    ]
    if len(rangees_calcul) != len(mois_attendus):
        anomalies.append(
            f"Calcul TVA : {len(rangees_calcul)} mois au lieu de {len(mois_attendus)}"
        )

    derniere_detail = max(len(rangees) + 1, 2)
    total_base_col = 3 + len(taux) * 2
    total_tva_col = total_base_col + 1
    total_ttc_col = total_base_col + 2
    for index, mois in enumerate(mois_attendus, start=2):
        rangee = rangees_calcul[index - 2] if index - 2 < len(rangees_calcul) else ()
        if str(rangee[0] if rangee else "") != mois:
            anomalies.append(f"Calcul TVA ligne {index} : mois du tableau différent")
        for position, valeur in enumerate(taux):
            critere = f'"{_libelle_taux(valeur)}"'
            for decalage, source_colonne in ((0, "D"), (1, "E")):
                colonne = 3 + position * 2 + decalage
                attendu_formule = (
                    f"=SUMIFS(Detail!${source_colonne}$2:${source_colonne}${derniere_detail},"
                    f"Detail!$A$2:$A${derniere_detail},$A{index},"
                    f"Detail!$C$2:$C${derniere_detail},{critere})"
                )
                if calcul.cell(row=index, column=colonne).value != attendu_formule:
                    anomalies.append(
                        f"Calcul TVA ligne {index} : formule du taux {_libelle_taux(valeur)} différente"
                    )
        colonnes_base = [
            get_column_letter(3 + position * 2) for position in range(len(taux))
        ]
        colonnes_tva = [
            get_column_letter(4 + position * 2) for position in range(len(taux))
        ]
        attendu_base = "=SUM(" + ",".join(f"{colonne}{index}" for colonne in colonnes_base) + ")"
        attendu_tva = "=SUM(" + ",".join(f"{colonne}{index}" for colonne in colonnes_tva) + ")"
        attendu_ttc = (
            f"={get_column_letter(total_base_col)}{index}"
            f"+{get_column_letter(total_tva_col)}{index}"
        )
        if calcul.cell(row=index, column=total_base_col).value != attendu_base:
            anomalies.append(f"Calcul TVA ligne {index} : total base différent")
        if calcul.cell(row=index, column=total_tva_col).value != attendu_tva:
            anomalies.append(f"Calcul TVA ligne {index} : total TVA différent")
        if calcul.cell(row=index, column=total_ttc_col).value != attendu_ttc:
            anomalies.append(f"Calcul TVA ligne {index} : total TTC différent")

    ligne_totaux = len(mois_attendus) + 2 if mois_attendus else 3
    derniere_mois = len(mois_attendus) + 1 if mois_attendus else 2
    for colonne in range(3, total_ttc_col + 1):
        lettre = get_column_letter(colonne)
        attendu_total = f"=SUM({lettre}2:{lettre}{derniere_mois})"
        if calcul.cell(row=ligne_totaux, column=colonne).value != attendu_total:
            anomalies.append(f"Calcul TVA ligne TOTAL : formule différente en {lettre}")
    return anomalies


def _verifier_pdf(
    dossier: Path, factures: list[FactureEnBase], chemins: Chemins
) -> list[str]:
    attendus: dict[Path, tuple[Path, FactureEnBase]] = {}
    anomalies: list[str] = []
    for facture in factures:
        if not facture.fichier_archive:
            continue
        source = fichiers.resoudre_archive(facture.fichier_archive, chemins.archives)
        if source is None or not source.is_file():
            anomalies.append(
                f"PDF source introuvable pour la facture {facture.numero_facture}"
            )
            continue
        relatif = _relatif_pdf(facture, source)
        attendus[relatif] = (source, facture)

    racine = dossier / "factures"
    copies = (
        {chemin.relative_to(dossier) for chemin in racine.rglob("*.pdf")}
        if racine.is_dir()
        else set()
    )
    for relatif in sorted(set(attendus) - copies):
        anomalies.append(f"PDF manquant : {relatif}")
    for relatif in sorted(copies - set(attendus)):
        anomalies.append(f"PDF en trop : {relatif}")
    for relatif, (source, facture) in attendus.items():
        copie = dossier / relatif
        if not copie.is_file():
            continue
        try:
            empreinte_source = _sha256(source)
            empreinte_copie = _sha256(copie)
        except OSError as exc:
            anomalies.append(f"PDF illisible ({relatif}) : {exc}")
            continue
        if empreinte_source != empreinte_copie:
            anomalies.append(f"PDF différent : {relatif}")
        if facture.sha256 and empreinte_copie != facture.sha256:
            anomalies.append(
                f"PDF différent de l'empreinte enregistrée : {relatif}"
            )
        problemes = verification_pdf.verifier_pdf(
            copie,
            xml_facturx=verification_pdf.facturx_attendu(facture),
        )
        for probleme in problemes:
            anomalies.append(f"{probleme} ({relatif})")
    return anomalies


def _verifier_dossier(
    dossier: Path,
    factures: list[FactureEnBase],
    lignes: list[LigneEcriture],
    chemins: Chemins,
) -> list[str]:
    anomalies: list[str] = []
    anomalies.extend(_verifier_fec(dossier / "ecritures_fec.txt", lignes))
    anomalies.extend(_verifier_csv(dossier / "ecritures.csv", lignes))
    anomalies.extend(_verifier_suivi(dossier / "suivi_factures.xlsx", factures))
    anomalies.extend(_verifier_tva(dossier / "calcul_tva.xlsx", factures))
    anomalies.extend(_verifier_pdf(dossier, factures, chemins))
    anomalies.extend(_verifier_manifeste(dossier, factures, lignes))
    if not (dossier / "LISEZ-MOI.txt").is_file():
        anomalies.append("LISEZ-MOI absent")
    return anomalies


def _ecrire_dossier(
    cible: Path,
    factures: list[FactureEnBase],
    lignes: list[LigneEcriture],
    chemins: Chemins,
) -> tuple[int, list[str]]:
    avertissements: list[str] = []
    cible.mkdir(parents=True, exist_ok=True)
    ecrire_fec(lignes, cible / "ecritures_fec.txt")
    ecrire_csv(lignes, cible / "ecritures.csv")

    for classeur, nom in (
        (chemins.suivi_xlsx, "suivi_factures.xlsx"),
        (chemins.tva_xlsx, "calcul_tva.xlsx"),
    ):
        if Path(classeur).exists():
            try:
                ecriture_atomique.copier_fichier(Path(classeur), cible / nom)
            except OSError as exc:
                logger.warning("Copie du classeur impossible (%s) : %s", nom, exc)
                avertissements.append(
                    f"Le classeur « {nom} » n'a pas pu être copié dans le dossier "
                    f"comptable : {_detail_erreur(exc)}."
                )
        else:
            avertissements.append(f"Le classeur « {nom} » est absent.")

    _copies_pdf, alertes_pdf = _copier_pdf(factures, chemins, cible)
    avertissements.extend(alertes_pdf)
    _supprimees, alertes_orphelines = _nettoyer_copies_orphelines(
        factures, chemins, cible
    )
    avertissements.extend(alertes_orphelines)
    nb_pdf = (
        len(list((cible / "factures").rglob("*.pdf")))
        if (cible / "factures").exists()
        else 0
    )
    ecriture_atomique.ecrire_texte(
        cible / "LISEZ-MOI.txt", _lire_moi(cible, len(factures), nb_pdf)
    )
    _ecrire_manifeste(cible, factures, lignes)
    return nb_pdf, avertissements


def _recuperer_ancien_dossier(cible: Path) -> str:
    """Restaure un dossier laisse en attente par une coupure brutale.

    Le remplacement deplace d'abord l'ancien dossier sous un nom cache, puis
    installe le nouveau. Si l'application est tuee entre les deux operations,
    le prochain passage remet l'ancien dossier a sa place avant de reconstruire.

    Returns:
        Un avertissement si un dossier a ete restaure, sinon une chaine vide.
    """
    if cible.exists():
        return ""
    candidats: list[tuple[float, Path]] = []
    for candidat in cible.parent.glob(f".{cible.name}.ancien-*"):
        if not candidat.exists():
            continue
        try:
            candidats.append((candidat.stat().st_mtime, candidat))
        except OSError:
            continue
    echecs = 0
    for _date, candidat in sorted(candidats, reverse=True):
        try:
            os.replace(candidat, cible)
        except OSError as exc:
            logger.warning("Restauration impossible (%s) : %s", candidat, exc)
            echecs += 1
            continue
        logger.warning("Dossier comptable restauré après une interruption : %s", cible)
        return (
            "Une exportation précédente a été interrompue. "
            "L'ancien dossier du comptable a été remis en place."
        )
    if echecs:
        return (
            "Une exportation précédente a été interrompue, mais son ancien dossier "
            "n'a pas pu être remis en place. Vérifiez le dossier du comptable."
        )
    return ""


def _nettoyer_staging_orphelin(cible: Path) -> str:
    """Supprime les dossiers temporaires laisses par une exportation tuee."""
    restes = [
        chemin
        for chemin in cible.parent.glob(f".{cible.name}-*")
        if chemin.is_dir()
    ]
    if not restes:
        return ""
    for reste in restes:
        shutil.rmtree(reste, ignore_errors=True)
    if any(reste.exists() for reste in restes):
        return (
            "Une exportation précédente a été interrompue, mais certains fichiers "
            "temporaires n'ont pas pu être supprimés."
        )
    return (
        "Une exportation précédente a été interrompue. "
        "Les fichiers temporaires laissés par cette exportation ont été nettoyés."
    )


def _remplacer_dossier(source: Path, cible: Path) -> None:
    """Remplace le dossier cible par le dossier source, ou garde l'ancien."""
    ancien: Path | None = None
    if cible.exists():
        ancien = cible.with_name(f".{cible.name}.ancien-{uuid.uuid4().hex}")
        try:
            os.replace(cible, ancien)
        except BaseException:
            if ancien.exists() and not cible.exists():
                try:
                    os.replace(ancien, cible)
                except BaseException:
                    logger.exception(
                        "Restauration impossible du dossier comptable : %s", ancien
                    )
            raise
    try:
        os.replace(source, cible)
    except BaseException:
        if ancien is not None and ancien.exists():
            try:
                os.replace(ancien, cible)
            except BaseException:
                logger.exception(
                    "Restauration impossible du dossier comptable : %s", ancien
                )
        raise
    if ancien is not None:
        if ancien.is_dir():
            shutil.rmtree(ancien, ignore_errors=True)
        else:
            ancien.unlink(missing_ok=True)


def preparer(
    base: BaseFactures,
    chemins: Chemins,
    dossier: Path | None = None,
    *,
    strict: bool = False,
    signaler_sans_pdf: bool = True,
) -> dict[str, object]:
    """Regenere entierement le dossier du comptable.

    Le nouveau dossier est construit dans un dossier temporaire, puis compare
    a la base (FEC, CSV, classeurs, PDF). L'ancien dossier n'est remplace que
    si tous les controles passent. Sinon il reste intact.

    Par defaut, une erreur est transformee en avertissement pour ne jamais
    bloquer un tri. Avec ``strict=True``, elle est levee : la correction
    volontaire peut alors annuler la base et les fichiers deja ecrits.

    Returns:
        Un dictionnaire avec ``ok`` (succes complet), les compteurs et les
        avertissements. ``ok`` vaut False si une erreur a ete interceptee.
    """
    cible = Path(dossier) if dossier is not None else Path(chemins.comptable)
    avertissements: list[str] = []
    staging: Path | None = None
    try:
        cible.parent.mkdir(parents=True, exist_ok=True)
        restauration = _recuperer_ancien_dossier(cible)
        if restauration:
            avertissements.append(restauration)
        nettoyage = _nettoyer_staging_orphelin(cible)
        if nettoyage:
            avertissements.append(nettoyage)
        staging = Path(
            tempfile.mkdtemp(prefix=f".{cible.name}-", dir=cible.parent)
        )
        factures = base.toutes_les_factures()
        lignes = ecritures_des_factures(factures)
        if signaler_sans_pdf:
            avertissements.extend(_avertissements_sans_pdf(factures))
        nb_pdf, alertes_dossier = _ecrire_dossier(staging, factures, lignes, chemins)
        avertissements.extend(alertes_dossier)

        anomalies = _verifier_dossier(staging, factures, lignes, chemins)
        if anomalies:
            raise ValueError("; ".join(anomalies))

        total_debit = round(sum(ligne.debit for ligne in lignes), 2)
        total_credit = round(sum(ligne.credit for ligne in lignes), 2)
        if abs(total_debit - total_credit) > 0.01:
            raise ValueError(
                "Les écritures comptables ne s'équilibrent pas au centime."
            )

        _remplacer_dossier(staging, cible)
        logger.info(
            "Dossier comptable a jour : %s (%d facture(s), %d ecriture(s), %d PDF)",
            cible,
            len(factures),
            len(lignes),
            nb_pdf,
        )
        return {
            "dossier": str(cible),
            "ok": True,
            "factures": len(factures),
            "ecritures": len(lignes),
            "pdf": nb_pdf,
            "equilibre": True,
            "avertissements": avertissements,
        }
    except Exception as exc:  # jamais bloquant pour le tri
        logger.exception("Dossier comptable impossible a preparer : %s", exc)
        if strict:
            raise
        conservation = (
            "L'ancien dossier est conservé."
            if cible.exists()
            else "Aucun dossier comptable n'a été publié."
        )
        avertissements.append(
            "Le dossier du comptable n'a pas pu être entièrement mis à jour. "
            f"{conservation} "
            f"Détail : {_detail_erreur(exc)}"
        )
        return {
            "dossier": str(cible),
            "ok": False,
            "factures": 0,
            "ecritures": 0,
            "pdf": 0,
            "equilibre": False,
            "avertissements": avertissements,
        }
    except BaseException as exc:
        message = "L'exportation du dossier comptable a été interrompue. "
        if cible.exists():
            logger.warning(
                "Exportation interrompue : l'ancien dossier du comptable est conservé."
            )
            message += "L'ancien dossier du comptable est conservé."
        else:
            logger.error(
                "Exportation interrompue : le dossier du comptable n'est pas à sa place ; "
                "il sera restauré au prochain lancement."
            )
            message += (
                "Le dossier du comptable n'est pas à sa place ; "
                "vérifiez-le avant de le transmettre."
            )
        if isinstance(exc, KeyboardInterrupt):
            raise KeyboardInterrupt(message) from None
        raise
    finally:
        if staging is not None:
            shutil.rmtree(staging, ignore_errors=True)
