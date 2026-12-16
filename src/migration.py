"""Rapport de migration des donnees deja enregistrees.

Le logiciel lit desormais les avoirs en valeur absolue et applique le signe une
seule fois. La base n'est pas modifiee par ce rapport : il montre seulement les
lignes anciennes a verifier, les PDF sans chemin d'archive et les copies
orphelines du dossier comptable.
"""

from __future__ import annotations

import logging
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any

from src import ecriture_atomique
from src.config import RACINE, Chemins
from src.fichiers import resoudre_archive

logger = logging.getLogger(__name__)

RAPPORT = RACINE / "RAPPORT_MIGRATION.txt"


def _lire_lignes(chemins: Chemins) -> list[sqlite3.Row]:
    base = sqlite3.connect(f"file:{Path(chemins.base_db)}?mode=ro", uri=True)
    base.row_factory = sqlite3.Row
    try:
        return base.execute("SELECT * FROM factures ORDER BY id").fetchall()
    finally:
        base.close()


def analyser(chemins: Chemins) -> dict[str, Any]:
    """Compte les lignes qui meritent une verification, sans rien changer."""
    try:
        lignes = _lire_lignes(chemins)
    except sqlite3.Error as exc:
        return {
            "erreur": f"Base illisible : {exc}",
            "total": 0,
            "avoirs_negatifs": [],
            "archives_vides": [],
            "archives_introuvables": [],
            "chemins_relatifs": 0,
            "pdf_orphelins": [],
        }

    avoirs_negatifs: list[dict[str, Any]] = []
    archives_vides: list[dict[str, Any]] = []
    archives_introuvables: list[dict[str, Any]] = []
    relatifs = 0
    references: set[Path] = set()

    for ligne in lignes:
        resume = {
            "id": int(ligne["id"]),
            "fournisseur": ligne["fournisseur_normalise"],
            "numero": ligne["numero_facture"],
            "date": ligne["date_facture"],
            "type": ligne["type"],
            "ht": float(ligne["montant_ht"]),
            "tva": float(ligne["montant_tva_total"]),
            "ttc": float(ligne["montant_ttc"]),
            "archive": ligne["fichier_archive"],
        }
        if ligne["type"] == "AVOIR" and (
            resume["ht"] < 0 or resume["tva"] < 0 or resume["ttc"] < 0
        ):
            avoirs_negatifs.append(resume)
        if not str(ligne["fichier_archive"] or "").strip():
            archives_vides.append(resume)
            continue
        chemin = Path(str(ligne["fichier_archive"]))
        if not chemin.is_absolute():
            relatifs += 1
        resolu = resoudre_archive(str(ligne["fichier_archive"]), chemins.archives)
        if resolu is None or not resolu.is_file():
            archives_introuvables.append(resume)
        else:
            references.add(
                Path("factures") / str(ligne["date_facture"])[:7] / resolu.name
            )

    orphelins: list[str] = []
    racine_pdf = Path(chemins.comptable) / "factures"
    if racine_pdf.is_dir():
        for pdf in racine_pdf.rglob("*.pdf"):
            if pdf.relative_to(Path(chemins.comptable)) not in references:
                orphelins.append(str(pdf.relative_to(Path(chemins.comptable))))

    return {
        "erreur": "",
        "total": len(lignes),
        "avoirs_negatifs": avoirs_negatifs,
        "archives_vides": archives_vides,
        "archives_introuvables": archives_introuvables,
        "chemins_relatifs": relatifs,
        "pdf_orphelins": sorted(orphelins),
    }


def _texte(rapport: dict[str, Any], chemins: Chemins) -> str:
    lignes = [
        "RAPPORT DE MIGRATION DES DONNÉES",
        "",
        f"Date       : {datetime.now().strftime('%d/%m/%Y à %H:%M')}",
        f"Base       : {chemins.base_db}",
        f"Factures   : {rapport['total']}",
        "",
        "Aucune donnée n'a été modifiée par ce rapport.",
        "",
    ]
    if rapport["erreur"]:
        lignes.extend([f"ERREUR : {rapport['erreur']}", ""])
        return "\n".join(lignes)

    lignes.append(f"1. Avoirs lus avec des montants négatifs : {len(rapport['avoirs_negatifs'])}")
    for avoir in rapport["avoirs_negatifs"]:
        lignes.extend(
            [
                f"   - id {avoir['id']} | {avoir['fournisseur']} | {avoir['numero']} | "
                f"type AVOIR | {avoir['date']} | HT {avoir['ht']:.2f} | "
                f"TVA {avoir['tva']:.2f} | TTC {avoir['ttc']:.2f}",
                f"     valeurs actuelles : HT {_montant_francais(avoir['ht'])} | "
                f"TVA {_montant_francais(avoir['tva'])} | TTC {_montant_francais(avoir['ttc'])}",
                f"     valeurs proposées : HT {_montant_francais(abs(avoir['ht']))} | "
                f"TVA {_montant_francais(abs(avoir['tva']))} | TTC {_montant_francais(abs(avoir['ttc']))}",
            ]
        )
    lignes.extend(
        [
            "   Le logiciel lit ces avoirs en valeur absolue. La base garde encore",
            "   ces montants négatifs : la correction est seulement proposée.",
            "",
            f"2. Factures sans chemin de PDF : {len(rapport['archives_vides'])}",
        ]
    )
    for ligne in rapport["archives_vides"]:
        lignes.append(
            f"   - id {ligne['id']} | {ligne['fournisseur']} | {ligne['numero']}"
        )
    lignes.extend(
        [
            "",
            f"3. Chemins de PDF introuvables : {len(rapport['archives_introuvables'])}",
        ]
    )
    for ligne in rapport["archives_introuvables"]:
        lignes.append(f"   - id {ligne['id']} | {ligne['archive']}")
    lignes.extend(
        [
            "",
            f"4. Chemins d'archive relatifs (ancienne forme) : {rapport['chemins_relatifs']}",
            "   Ils restent lus correctement. Les nouveaux chemins sont absolus.",
            "",
            f"5. Copies de PDF orphelines dans le dossier comptable : {len(rapport['pdf_orphelins'])}",
        ]
    )
    for chemin in rapport["pdf_orphelins"][:50]:
        lignes.append(f"   - {chemin}")
    if len(rapport["pdf_orphelins"]) > 50:
        lignes.append(f"   ... et {len(rapport['pdf_orphelins']) - 50} autre(s).")
    lignes.extend(
        [
            "",
            "ATTENTION : ce rapport ne réécrit pas les fichiers existants.",
        ]
    )
    if rapport["avoirs_negatifs"]:
        avoirs = ", ".join(
            f"{avoir['fournisseur']} (n° {avoir['numero']})"
            for avoir in rapport["avoirs_negatifs"]
        )
        lignes.extend(
            [
                f"L'avoir {avoirs} est encore enregistré avec des montants négatifs "
                "dans la base.",
                "Les exports disponibles sont régénérés depuis cette base : le logiciel",
                "lit l'avoir en valeur absolue et écrit les crédits correspondants.",
                "La correction des montants stockés reste une proposition non appliquée.",
                "",
                "PROPOSITION DE CORRECTION (NON APPLIQUÉE)",
                "   Cette proposition ne s'exécute jamais pendant un simple rapport.",
                "   Elle demande votre accord explicite et une sauvegarde vérifiée.",
                "   Contrôle en lecture seule : python corriger_avoir.py --dry-run",
                "   Application volontaire : python corriger_avoir.py --appliquer "
                "--confirmation JE_CONFIRME --sauvegarde <dossier>",
                "",
            ]
        )
    else:
        lignes.append("Aucun avoir négatif n'a été trouvé dans la base.")
    lignes.extend(
        [
            "Aucune migration n'a été appliquée. Une correction de la ligne avoir",
            "existante sera proposée séparément, après sauvegarde et accord.",
            "",
        ]
    )
    return "\n".join(lignes)


def _date_sauvegarde(dossier: Path | str) -> str:
    """Date stable du dossier de sauvegarde, sans heure courante."""
    try:
        return datetime.strptime(Path(dossier).name, "%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError:
        return datetime.now().strftime("%d/%m/%Y")


def _montant_francais(valeur: float) -> str:
    return f"{valeur:+.2f} €".replace(".", ",")


def ecrire_rapport_correction_avoir(
    chemins: Chemins,
    dossier_sauvegarde: Path | str,
    *,
    identifiant: int,
    avant: tuple[float, float, float],
    apres: tuple[float, float, float],
    destination: Path | str | None = None,
) -> Path:
    """Ecrit le rapport d'une correction d'avoir deja appliquee.

    La date vient du nom du dossier de sauvegarde : deux regenerations
    successives produisent donc exactement le meme texte. Le rapport generique
    `ecrire` ne doit pas etre utilise apres cette correction.

    Raises:
        ValueError: si la ligne n'est pas un avoir ou si les montants lus ne
        correspondent pas aux montants annonces.
    """
    lignes = _lire_lignes(chemins)
    ligne = next((element for element in lignes if int(element["id"]) == identifiant), None)
    if ligne is None:
        raise ValueError(f"Facture {identifiant} introuvable pour le rapport.")
    if ligne["type"] != "AVOIR":
        raise ValueError(f"La facture {identifiant} n'est pas un avoir.")

    actuels = (
        round(float(ligne["montant_ht"]), 2),
        round(float(ligne["montant_tva_total"]), 2),
        round(float(ligne["montant_ttc"]), 2),
    )
    attendus = tuple(round(float(valeur), 2) for valeur in apres)
    if actuels != attendus:
        raise ValueError(
            f"Les montants de la facture {identifiant} ne sont pas ceux du rapport : "
            f"{actuels} au lieu de {attendus}."
        )

    analyse = analyser(chemins)
    if analyse["erreur"] or analyse["total"] != len(lignes):
        raise ValueError(f"Rapport impossible : {analyse.get('erreur') or 'total incohérent'}")
    if analyse["avoirs_negatifs"]:
        raise ValueError("Le rapport ne peut pas affirmer une correction encore absente de la base.")

    sauvegarde = Path(dossier_sauvegarde).as_posix()
    contenu = "\n".join(
        [
            "RAPPORT DE MIGRATION DES DONNÉES",
            "",
            f"Date       : {_date_sauvegarde(dossier_sauvegarde)}",
            f"Base       : {chemins.base_db}",
            f"Factures   : {analyse['total']}",
            "",
            f"CORRECTION APPLIQUÉE : avoir {ligne['fournisseur']}",
            f"   - factures.id = {identifiant} | {ligne['fournisseur']} | "
            f"{ligne['numero_facture']} | {ligne['date_facture']}",
            f"   - avant : HT {_montant_francais(avant[0])} | "
            f"TVA {_montant_francais(avant[1])} | TTC {_montant_francais(avant[2])}",
            f"   - après : HT {_montant_francais(apres[0])} | "
            f"TVA {_montant_francais(apres[1])} | TTC {_montant_francais(apres[2])}",
            f"   - sauvegarde : {sauvegarde}",
            "   Aucune autre ligne de la base n'a été modifiée.",
            "",
            f"1. Avoirs lus avec des montants négatifs : {len(analyse['avoirs_negatifs'])}",
            f"2. Factures sans chemin de PDF : {len(analyse['archives_vides'])}",
            f"3. Chemins de PDF introuvables : {len(analyse['archives_introuvables'])}",
            f"4. Chemins d'archive relatifs (ancienne forme) : {analyse['chemins_relatifs']}",
            f"5. Copies de PDF orphelines dans le dossier comptable : {len(analyse['pdf_orphelins'])}",
            "",
            "La correction de signe est appliquée. Les tableaux et le dossier comptable",
            "ont été régénérés. La sauvegarde pré-correction reste disponible.",
            "",
        ]
    )
    cible = Path(destination) if destination else RAPPORT
    ecriture_atomique.ecrire_texte(cible, contenu)
    try:
        cible.chmod(0o600)
    except OSError:
        logger.debug("Permissions du rapport non modifiables", exc_info=True)
    return cible


def _a_un_avoir(chemins: Chemins) -> bool:
    try:
        return any(ligne["type"] == "AVOIR" for ligne in _lire_lignes(chemins))
    except sqlite3.Error:
        return False


def ecrire(chemins: Chemins, chemin: Path | str | None = None) -> Path:
    """Ecrit le rapport de migration, sans modifier la base de factures.

    Apres une correction d'avoir, le rapport doit passer par
    `ecrire_rapport_correction_avoir` : l'ancien rapport generique ne doit pas
    effacer les faits deja appliques.
    """
    destination = Path(chemin) if chemin else RAPPORT
    rapport = analyser(chemins)
    if not rapport["avoirs_negatifs"] and _a_un_avoir(chemins):
        raise RuntimeError(
            "Un avoir est deja corrige : utilisez "
            "ecrire_rapport_correction_avoir pour regenerer le rapport."
        )
    contenu = _texte(rapport, chemins)
    ecriture_atomique.ecrire_texte(destination, contenu)
    try:
        destination.chmod(0o600)
    except OSError:
        logger.debug("Permissions du rapport non modifiables", exc_info=True)
    return destination
