"""Validation humaine des factures avant comptabilisation.

Une facture lue mais douteuse, d'un montant eleve ou d'un type inhabituel
n'est pas comptabilisee pendant le tri : elle attend dans `A_VERIFIER/` et
une ligne est gardee dans `factures_a_valider`. L'utilisateur peut ensuite :

- **valider** : la facture est enregistree, son PDF range et les exports
  comptables sont refaits ;
- **corriger puis valider** : les champs sont corriges, les montants recalcules
  avec les controles habituels, puis la facture est enregistree ;
- **refuser** : la facture n'est jamais comptabilisee et son PDF part dans
  `documents_ecartes/`.

Toutes les ecritures en base passent par une transaction unique : une facture
ne peut pas etre comptabilisee tout en restant en attente.
"""

from __future__ import annotations

import logging
import shutil
from pathlib import Path
from typing import Any, cast

from src import corrections, fichiers, identite, tva
from src.config import Chemins
from src.database import (
    BaseFactures,
    DoublonDetecte,
    FactureAValider,
    sha256_fichier,
)
from src.extractor import FactureExtraite, LigneTVA

logger = logging.getLogger(__name__)

TYPES_ACCEPTES = {"FACTURE", "AVOIR"}
TYPES_COMPTABLES_DOCUMENT = {"facture", "avoir"}


# ---------------------------------------------------------------------------
# Fichiers en attente
# ---------------------------------------------------------------------------
def chemin_pdf(chemins: Chemins, facture: FactureAValider) -> Path | None:
    """PDF de la facture en attente, uniquement s'il est bien dans A_VERIFIER."""
    stocke = str(facture.fichier_archive or "").strip()
    if not stocke:
        return None
    racine = Path(chemins.a_verifier).resolve()
    nom = Path(stocke).name
    candidats = [Path(stocke), Path(chemins.a_verifier) / nom]
    for candidat in candidats:
        try:
            resolu = candidat.resolve()
            if resolu.is_file() and resolu.is_relative_to(racine):
                return resolu
        except (OSError, ValueError):
            continue
    return None


def _nettoyer_rapport(pdf: Path) -> None:
    """Retire le rapport d'anomalie lie au PDF, devenu inutile."""
    try:
        pdf.with_name(pdf.stem + "_ANOMALIE.txt").unlink(missing_ok=True)
    except OSError as exc:
        logger.debug("Rapport d'anomalie non supprime (%s) : %s", pdf, exc)


# ---------------------------------------------------------------------------
# Controles avant enregistrement
# ---------------------------------------------------------------------------
def _verifier_doublons(
    base: BaseFactures,
    en_attente: FactureAValider,
    facture: FactureExtraite,
    entite_distincte: bool,
) -> str | None:
    """Retourne un message si la facture corregee ferait doublon, sinon None."""
    avoir = bool(facture.est_un_avoir or facture.type_document == "avoir")
    type_facture = "AVOIR" if avoir else "FACTURE"
    if en_attente.sha256 and base.facture_par_sha(en_attente.sha256) is not None:
        return (
            "Cette facture est déjà enregistrée dans les tableaux. "
            "Elle ne peut pas être validée deux fois."
        )
    existante = base.facture_en_doublon(
        facture.fournisseur_brut,
        facture.numero_facture,
        type_facture,
        entite_distincte=entite_distincte,
    )
    if existante is not None:
        return (
            f"Une autre facture n° {facture.numero_facture} existe déjà pour "
            f"{existante.fournisseur}. Corrigez le numéro ou refusez cette facture."
        )
    autre = base.facture_a_valider_par_entite(
        facture.fournisseur_brut,
        facture.numero_facture,
        type_facture,
        exclure_id=en_attente.id,
    )
    if autre is not None:
        return (
            f"Une autre facture n° {facture.numero_facture} est déjà en attente "
            f"de validation pour {autre.fournisseur}. "
            "Corrigez le numéro ou refusez l'une des deux."
        )
    return None


def _controler_avoir_valide(
    base: BaseFactures,
    en_attente: FactureAValider,
    facture: FactureExtraite,
    normalise: str,
) -> tuple[int | None, str | None]:
    """Retrouve et controle la facture d'origine d'un avoir."""
    from src import pipeline

    origine_brute = (facture.numero_facture_origine or "").strip()
    if not origine_brute:
        return None, (
            "Le numéro de la facture d'origine est absent sur cet avoir. "
            "Corrigez l'avoir ou refusez-le."
        )
    origine = base.facture_origine(facture.fournisseur_brut, origine_brute)
    if origine is None:
        return None, (
            f"La facture d'origine n° {origine_brute} n'a pas été trouvée pour "
            f"{normalise}. Enregistrez ou validez d'abord la facture d'origine, "
            "ou refusez cet avoir."
        )
    _, anomalies = pipeline._controler_avoir(facture, normalise, base)
    if anomalies:
        return None, (
            "Cet avoir n'est pas cohérent avec sa facture d'origine : "
            f"{anomalies[0]} Corrigez-le ou refusez-le."
        )
    return origine.id, None


def _finaliser(
    chemins: Chemins,
    base: BaseFactures,
    en_attente: FactureAValider,
    facture: FactureExtraite,
) -> tuple[bool, str]:
    """Controle, range le PDF et enregistre la facture validee."""
    from src import pipeline

    anomalies = pipeline.controler_facture(facture)
    if anomalies:
        return (
            False,
            "La facture ne peut pas être validée en l'état : "
            f"{anomalies[0]} Utilisez « Corriger » pour réparer la facture, "
            "ou « Refuser ».",
        )

    normalise, entite_distincte = base.cle_validation(facture)
    doublon = _verifier_doublons(base, en_attente, facture, entite_distincte)
    if doublon:
        return False, doublon

    origine_id: int | None = None
    if facture.est_un_avoir:
        origine_id, probleme_avoir = _controler_avoir_valide(
            base, en_attente, facture, normalise
        )
        if probleme_avoir:
            return False, probleme_avoir

    pdf = chemin_pdf(chemins, en_attente)
    if pdf is None:
        return (
            False,
            "Le PDF de cette facture est introuvable dans « À vérifier ». "
            "Remettez-le dans le dossier avant de valider, ou refusez la facture.",
        )
    try:
        empreinte_pdf = sha256_fichier(pdf)
    except OSError:
        return (
            False,
            "Le PDF de cette facture est illisible dans « À vérifier ». "
            "Remettez-le dans le dossier avant de valider, ou refusez la facture.",
        )
    if en_attente.sha256 and empreinte_pdf != en_attente.sha256:
        return (
            False,
            "Le PDF de cette facture a été modifié depuis le tri. "
            "Remettez le PDF d'origine dans « À vérifier », ou refusez la facture.",
        )
    dossier = Path(chemins.archives) / fichiers.slug_court(
        normalise, fichiers.LONGUEUR_DOSSIER_FOURNISSEUR
    )
    try:
        dossier.mkdir(parents=True, exist_ok=True)
        destination = fichiers.chemin_libre(
            dossier,
            fichiers.nom_archive(
                facture.date_facture, normalise, facture.numero_facture
            ),
        )
        shutil.move(str(pdf), str(destination))
    except OSError as exc:
        logger.error("PDF non range a la validation (%s) : %s", pdf, exc)
        return (
            False,
            "Le PDF n'a pas pu être rangé dans les archives. "
            "La facture reste en attente de validation.",
        )
    nouveau_chemin = str(destination.resolve())

    try:
        base.valider_a_valider(
            en_attente.id,
            facture,
            empreinte=en_attente.sha256,
            fichier_archive=nouveau_chemin,
            facture_origine_id=origine_id,
        )
    except DoublonDetecte as exc:
        _remettre_en_attente(pdf, destination)
        return False, (
            "La facture n'a pas pu être validée : "
            f"{exc.motif}. Corrigez le numéro ou refusez la facture."
        )
    except Exception:
        logger.exception("Validation impossible de la facture en attente %s", en_attente.id)
        _remettre_en_attente(pdf, destination)
        return (
            False,
            "La validation n'a pas pu être enregistrée. Réessayez dans un instant.",
        )

    _nettoyer_rapport(pdf)
    avertissements = corrections.rafraichir_exports(base, chemins)
    message = (
        "La facture est validée. Les tableaux et le dossier du comptable "
        "sont à jour."
    )
    if avertissements:
        message += " Points à vérifier : " + " ".join(avertissements)
    logger.info(
        "Facture en attente %s validee : %s n° %s du %s, %.2f EUR",
        en_attente.id,
        facture.fournisseur_brut,
        facture.numero_facture,
        facture.date_facture,
        facture.montant_ttc,
    )
    return True, message


def _remettre_en_attente(pdf: Path, destination: Path) -> None:
    """Remet le PDF dans A_VERIFIER si l'enregistrement en base echoue."""
    try:
        if destination.is_file() and not pdf.exists():
            shutil.move(str(destination), str(pdf))
    except OSError:
        logger.exception("PDF non remis dans A_VERIFIER apres echec de validation")


# ---------------------------------------------------------------------------
# Operations publiques
# ---------------------------------------------------------------------------
def valider(chemins: Chemins, identifiant: int) -> tuple[bool, str]:
    """Valide une facture en attente telle qu'elle a ete lue."""
    base = BaseFactures(chemins.base_db)
    en_attente = base.facture_a_valider(int(identifiant))
    if en_attente is None:
        return (
            False,
            "Cette facture n'est plus en attente de validation. "
            "Fermez la fenêtre et rouvrez-la.",
        )
    type_document = str(en_attente.type_document or "").strip().lower()
    if type_document not in TYPES_COMPTABLES_DOCUMENT or en_attente.type not in TYPES_ACCEPTES:
        return (
            False,
            "Ce document n'est ni une facture ni un avoir. Utilisez « Corriger » "
            "pour choisir son type, ou « Refuser ».",
        )
    try:
        facture = en_attente.vers_facture()
    except Exception:
        return (
            False,
            "Corrigez cette facture avant de la valider : sa date ou ses montants "
            "sont illisibles.",
        )
    return _finaliser(chemins, base, en_attente, facture)


def corriger_et_valider(
    chemins: Chemins,
    identifiant: int,
    fournisseur: Any,
    numero: Any,
    date_facture: Any,
    montant_ttc: Any,
    type_document: Any = "FACTURE",
    taux_tva: Any = "",
    numero_origine: Any = None,
    destinataire: Any = None,
    siren: Any = None,
    numero_tva: Any = None,
    iban: Any = None,
) -> tuple[bool, str]:
    """Corrige une facture en attente avec les controles habituels, puis la valide."""
    base = BaseFactures(chemins.base_db)
    en_attente = base.facture_a_valider(int(identifiant))
    if en_attente is None:
        return (
            False,
            "Cette facture n'est plus en attente de validation. "
            "Fermez la fenêtre et rouvrez-la.",
        )

    devise = str(en_attente.devise or "EUR").strip().upper() or "EUR"
    if devise != "EUR":
        return (
            False,
            f"Cette facture est en devise étrangère ({devise}) : elle ne peut pas "
            "être comptabilisée en euros. Corrigez le PDF puis replacez-le, ou "
            "refusez-la.",
        )
    if en_attente.autoliquidation:
        return (
            False,
            "Cette facture est en autoliquidation : elle ne peut pas être "
            "comptabilisée ici en l'état. Corrigez le PDF puis replacez-le, ou "
            "refusez-la.",
        )

    nom = corrections._texte_propre(fournisseur, 120)
    if not nom:
        return False, "Tapez le nom du fournisseur."

    numero_propre = corrections._texte_propre(numero, 60)
    if not numero_propre:
        return False, "Tapez le numéro de la facture."

    jour = corrections.lire_date(date_facture)
    if jour is None:
        return False, (
            "La date n'est pas correcte. Utilisez le calendrier, ou le format 05/11/2026."
        )

    total = corrections.lire_montant(montant_ttc)
    if total is None:
        return False, "Le montant total n'est pas correct. Tapez par exemple 1 234,56."

    type_propre = str(type_document or "FACTURE").strip().upper()
    if type_propre not in TYPES_ACCEPTES:
        type_propre = "FACTURE"

    taux_impose: float | None = None
    if str(taux_tva if taux_tva is not None else "").strip():
        taux_impose = corrections.lire_taux_tva(taux_tva)
        if taux_impose is None:
            choix = ", ".join(
                f"{taux:g} %".replace(".", ",")
                for taux in sorted(tva.COMPTES_TVA, reverse=True)
            )
            return False, f"Choisissez un taux de TVA avec compte comptable : {choix}."
        if not tva.taux_sans_compte(en_attente.ventilation):
            return False, (
                "Cette facture n'a pas de taux de TVA sans compte comptable "
                "à corriger."
            )

    montants_actuels_valides = (
        taux_impose is None
        and abs(total - en_attente.montant_ttc) < 0.005
        and not tva.anomalies_facture(
            en_attente.montant_ht,
            en_attente.montant_tva_total,
            en_attente.montant_ttc,
            en_attente.ventilation or [],
        )
    )
    if montants_actuels_valides:
        ht = en_attente.montant_ht
        tva_total = en_attente.montant_tva_total
        ventilation = [dict(ligne) for ligne in (en_attente.ventilation or [])]
    else:
        try:
            ht, tva_total, ventilation = corrections._nouveaux_montants(
                cast(Any, en_attente), total, taux_impose
            )
        except ValueError as exc:
            return False, f"La correction n'a pas été enregistrée. {exc}"

    avoir = type_propre == "AVOIR"
    origine_propre = en_attente.numero_facture_origine
    if avoir and numero_origine is not None and str(numero_origine).strip():
        origine_propre = corrections._texte_propre(numero_origine, 60)
    destinataire_propre = identite.nettoyer_destinataire(
        en_attente.destinataire if destinataire is None else destinataire
    )
    siren_propre = identite.normaliser_siren(
        en_attente.siren if siren is None else siren
    )
    tva_propre = identite.normaliser_tva(
        en_attente.numero_tva if numero_tva is None else numero_tva
    )
    iban_propre = identite.normaliser_iban(
        en_attente.iban if iban is None else iban
    )
    try:
        facture = FactureExtraite(
            type_document="avoir" if avoir else "facture",
            fournisseur_brut=nom,
            numero_facture=numero_propre,
            date_facture=jour,
            date_echeance="" if avoir else en_attente.date_echeance,
            montant_ht=ht,
            ventilation_tva=[
                LigneTVA(
                    taux=float(ligne.get("taux", 0.0) or 0.0),
                    base_ht=float(ligne.get("base_ht", 0.0) or 0.0),
                    montant_tva=float(ligne.get("montant_tva", 0.0) or 0.0),
                )
                for ligne in ventilation
            ],
            montant_tva_total=tva_total,
            montant_ttc=total,
            est_un_avoir=avoir,
            numero_facture_origine=origine_propre,
            devise=en_attente.devise or "EUR",
            autoliquidation=bool(en_attente.autoliquidation),
            destinataire=destinataire_propre,
            siren=siren_propre,
            numero_tva=tva_propre,
            iban=iban_propre,
        )
    except Exception as exc:
        logger.debug("Facture corrigee refusee par le schema : %s", exc)
        return False, "La correction n'a pas été enregistrée : les valeurs sont invalides."

    ok, message = _finaliser(chemins, base, en_attente, facture)
    if ok and taux_impose is not None:
        taux_texte = f"{taux_impose:g} %".replace(".", ",")
        message = message.replace(
            "La facture est validée.",
            f"La facture est corrigée avec le taux de TVA de {taux_texte} et validée.",
            1,
        )
    return ok, message


def refuser(chemins: Chemins, identifiant: int) -> tuple[bool, str]:
    """Refuse une facture en attente : son PDF part dans documents_ecartes/."""
    base = BaseFactures(chemins.base_db)
    en_attente = base.facture_a_valider(int(identifiant))
    if en_attente is None:
        return (
            False,
            "Cette facture n'est plus en attente de validation. "
            "Fermez la fenêtre et rouvrez-la.",
        )

    pdf = chemin_pdf(chemins, en_attente)
    destination: Path | None = None
    if pdf is not None:
        try:
            chemins.ecartes.mkdir(parents=True, exist_ok=True)
            destination = fichiers.chemin_libre(chemins.ecartes, pdf.name)
            shutil.move(str(pdf), str(destination))
        except OSError as exc:
            logger.error("PDF non deplace vers documents ecartes (%s) : %s", pdf, exc)
            return (
                False,
                "Le PDF n'a pas pu être déplacé dans « documents écartés ». "
                "La facture reste en attente de validation.",
            )

    try:
        base.supprimer_a_valider(en_attente.id)
    except Exception:
        logger.exception("Refus impossible de la facture en attente %s", en_attente.id)
        if pdf is not None and destination is not None:
            _remettre_en_attente(pdf, destination)
        return False, "Le refus n'a pas pu être enregistré. Réessayez dans un instant."

    if pdf is not None:
        _nettoyer_rapport(pdf)
        message = (
            "La facture est refusée : elle ne sera pas comptabilisée. "
            f"Le PDF est rangé dans « {chemins.ecartes.name} »."
        )
    else:
        message = "La facture est refusée : elle ne sera pas comptabilisée."
    logger.info(
        "Facture en attente %s refusee : %s n° %s",
        en_attente.id,
        en_attente.fournisseur,
        en_attente.numero_facture,
    )
    return True, message
