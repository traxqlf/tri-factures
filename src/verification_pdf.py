"""Verification d'integrite des PDF Factur-X.

Un PDF archive ou copie dans le dossier du comptable doit rester lisible en
entier. Un PDF tronque ou modifie ne doit jamais servir de justificatif :

- l'export comptable refuse de le copier et garde l'ancien dossier ;
- un controle periodique verifie le dossier d'archives et signale les PDF
  alteres.
"""

from __future__ import annotations

import json
import logging
from datetime import date, datetime
from pathlib import Path
from typing import Any

from src import ecriture_atomique, fichiers
from src.config import Chemins
from src.database import sha256_fichier
from src.extractor import extraire_depuis_xml, lire_xml_facturx

logger = logging.getLogger(__name__)

#: Nom du fichier d'etat du controle periodique, range a cote de la base.
FICHIER_ETAT = "verification_archives.json"

#: Jours entre deux controles periodiques automatiques des archives.
INTERVALLE_JOURS = 7

#: Taille lue en fin de PDF pour trouver la marque de fin.
TAILLE_FIN = 2048


def sha256(chemin: Path | str) -> str:
    """Empreinte SHA-256 du contenu binaire d'un fichier."""
    return sha256_fichier(chemin)


def facturx_attendu(facture: Any) -> bool:
    """Vrai si la facture a ete lue depuis le XML Factur-X."""
    source = str(getattr(facture, "source", "") or "").strip().lower()
    return source == "factur-x"


def verifier_pdf(
    chemin: Path | str,
    *,
    empreinte: str = "",
    xml_facturx: bool = False,
) -> list[str]:
    """Rouvre un PDF et verifie son empreinte, sa lisibilite et son XML.

    Returns:
        La liste des problemes trouves (vide si le PDF est sain).
    """
    fichier = Path(chemin)
    try:
        taille = fichier.stat().st_size
    except OSError as exc:
        return [f"PDF illisible : {exc}"]
    if taille <= 0:
        return ["PDF vide"]
    try:
        with fichier.open("rb") as flux:
            flux.seek(max(0, taille - TAILLE_FIN))
            fin = flux.read(TAILLE_FIN)
    except OSError as exc:
        return [f"PDF illisible : {exc}"]

    problemes: list[str] = []
    if b"%%EOF" not in fin:
        problemes.append("PDF tronqué : marque de fin absente")

    try:
        from pypdf import PdfReader

        lecteur = PdfReader(str(fichier))
        pages = list(lecteur.pages)
    except Exception as exc:
        problemes.append(f"PDF tronqué ou illisible : {exc}")
    else:
        if not pages:
            problemes.append("PDF illisible : aucune page")
        else:
            for page in pages:
                try:
                    contenu = page.get_contents()
                    if contenu is not None:
                        contenu.get_data()
                except Exception as exc:
                    problemes.append(f"PDF tronqué ou illisible : {exc}")
                    break

    if xml_facturx and not problemes:
        try:
            brut = lire_xml_facturx(fichier)
        except Exception as exc:
            logger.debug("Lecture du XML Factur-X impossible : %s", exc)
            brut = None
        if not brut:
            problemes.append("XML Factur-X absent du PDF")
        elif extraire_depuis_xml(brut) is None:
            problemes.append("XML Factur-X illisible ou incomplet")

    if empreinte:
        try:
            reelle = sha256(fichier)
        except OSError as exc:
            problemes.append(f"Empreinte illisible : {exc}")
        else:
            if reelle != str(empreinte).strip().lower():
                problemes.append("Empreinte SHA-256 différente de celle enregistrée")
    return problemes


def _description_facture(facture: Any) -> str:
    fournisseur = str(getattr(facture, "fournisseur", "") or "").strip()
    numero = str(getattr(facture, "numero_facture", "") or "").strip()
    if fournisseur:
        return f"{numero or 'sans numéro'} ({fournisseur})"
    return numero or "sans numéro"


def verifier_archives(base: Any, chemins: Chemins) -> dict[str, Any]:
    """Verifie chaque PDF du dossier d'archives et le compare a la base.

    Chaque facture dont le PDF est archive est rouverte. Son empreinte est
    comparee a celle enregistree et, pour une facture Factur-X, le XML doit
    toujours etre present. Les PDF presents dans le dossier mais absents de la
    base sont aussi controles pour detecter un fichier tronque.

    Returns:
        Un rapport avec ``ok``, ``verifiees``, ``anomalies`` et ``date``.
    """
    archives = Path(chemins.archives)
    anomalies: list[str] = []
    attendus: dict[Path, Any] = {}
    for facture in base.toutes_les_factures():
        if not str(getattr(facture, "fichier_archive", "") or "").strip():
            continue
        chemin = fichiers.resoudre_archive(facture.fichier_archive, archives)
        if chemin is None or not chemin.is_file():
            anomalies.append(
                f"PDF introuvable pour la facture {_description_facture(facture)}."
            )
            continue
        try:
            cle = chemin.resolve()
        except OSError:
            cle = chemin
        attendus[cle] = facture

    verifiees = 0
    vus: set[Path] = set()
    for cle, facture in attendus.items():
        problemes = verifier_pdf(
            cle,
            empreinte=str(getattr(facture, "sha256", "") or ""),
            xml_facturx=facturx_attendu(facture),
        )
        verifiees += 1
        vus.add(cle)
        if problemes:
            anomalies.append(
                f"PDF non conforme pour la facture {_description_facture(facture)} "
                f"({cle.name}) : {' ; '.join(problemes)}."
            )

    if archives.is_dir():
        for pdf in sorted(archives.rglob("*")):
            if not pdf.is_file() or pdf.suffix.lower() != ".pdf":
                continue
            try:
                cle = pdf.resolve()
            except OSError:
                cle = pdf
            if cle in vus:
                continue
            problemes = verifier_pdf(cle)
            verifiees += 1
            if problemes:
                anomalies.append(
                    f"PDF non conforme dans les archives ({pdf.name}) : "
                    f"{' ; '.join(problemes)}."
                )

    return {
        "ok": not anomalies,
        "verifiees": verifiees,
        "anomalies": anomalies,
        "date": datetime.now().astimezone().isoformat(timespec="seconds"),
    }


def _chemin_etat(chemins: Chemins) -> Path:
    return Path(chemins.base_db).with_name(FICHIER_ETAT)


def _lire_etat(chemins: Chemins) -> dict[str, Any] | None:
    try:
        donnees = json.loads(_chemin_etat(chemins).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    if not isinstance(donnees, dict):
        return None
    return {str(cle): valeur for cle, valeur in donnees.items()}


def _derniere_verification(chemins: Chemins) -> date | None:
    donnees = _lire_etat(chemins)
    if donnees is None:
        return None
    try:
        return date.fromisoformat(str(donnees.get("derniere_verification", "")))
    except ValueError:
        return None


def anomalies_enregistrees(chemins: Chemins) -> list[str]:
    """Anomalies du dernier contrôle enregistré, à réafficher si besoin."""
    donnees = _lire_etat(chemins)
    if donnees is None or donnees.get("ok") is not False:
        return []
    anomalies = donnees.get("anomalies")
    if not isinstance(anomalies, list):
        return []
    return [str(anomalie) for anomalie in anomalies]


def _enregistrer_verification(
    chemins: Chemins, jour: date, rapport: dict[str, Any]
) -> None:
    donnees = {
        "derniere_verification": jour.isoformat(),
        "ok": bool(rapport.get("ok")),
        "verifiees": int(rapport.get("verifiees", 0)),
        "anomalies": list(rapport.get("anomalies") or []),
    }
    try:
        ecriture_atomique.ecrire_texte(
            _chemin_etat(chemins),
            json.dumps(donnees, ensure_ascii=False, indent=2) + "\n",
        )
    except OSError as exc:
        logger.warning("Etat du contrôle des archives non enregistré : %s", exc)


def controler_periodiquement(
    base: Any,
    chemins: Chemins,
    *,
    aujourd_hui: date | None = None,
    intervalle_jours: int = INTERVALLE_JOURS,
) -> dict[str, Any] | None:
    """Verifie les archives si le dernier contrôle est assez ancien.

    Returns:
        Le rapport si un contrôle a eu lieu, None si le précédent est récent.
    """
    jour = aujourd_hui or date.today()
    derniere = _derniere_verification(chemins)
    if derniere is not None:
        ecart = (jour - derniere).days
        if 0 <= ecart < intervalle_jours:
            return None
    rapport = verifier_archives(base, chemins)
    _enregistrer_verification(chemins, jour, rapport)
    if rapport["ok"]:
        logger.info(
            "Contrôle des archives : %d PDF vérifié(s), aucun problème.",
            rapport["verifiees"],
        )
    else:
        for anomalie in rapport["anomalies"]:
            logger.warning("ARCHIVES : %s", anomalie)
    return rapport
