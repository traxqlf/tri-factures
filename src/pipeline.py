#!/usr/bin/env python3
"""Orchestrateur du tri quotidien des factures fournisseurs.

Etapes :
1. recuperation des PDF depuis Gmail et/ou Outlook (si la boite est configuree) ;
2. decompression des archives .zip deposees dans le dossier d'arrivee ;
3. traitement de chaque PDF : Factur-X d'abord, Gemini/Claude en repli ;
4. controle mathematique bloquant HT + TVA = TTC (tolerance 0,02 EUR) ;
5. ecriture en SQLite puis mise a jour des deux classeurs Excel ;
6. classement du PDF valide dans <dossier de rangement>/<FOURNISSEUR>/.

Les dossiers et classeurs sont fournis par `Chemins` : l'application graphique
y injecte les choix de l'utilisateur, la ligne de commande reprend les reglages
enregistres.

Utilisation :
    python main.py                # execution complete
    python main.py --sans-gmail   # uniquement les PDF deja dans entree_factures/
    python main.py --sans-outlook # ignorer la boite Outlook
    python main.py --sans-ia      # uniquement les PDF Factur-X (aucun appel API)
    python main.py --simulation   # essai a blanc : rien n'est ecrit ni deplace
"""

from __future__ import annotations

import argparse
import logging
import shutil
import sys
import threading
import zipfile
from dataclasses import asdict, dataclass, field
from datetime import date
from pathlib import Path
from typing import Callable

from src import (
    correction_avoir,
    excel_manager,
    export_comptable,
    fichiers,
    gmail_fetcher,
    identite,
    outlook_fetcher,
    permissions,
    rapports,
    sauvegarde,
    securite_logs,
    tva,
    verification_pdf,
)
from src.config import (
    EXT_PDF,
    LOG_DIR,
    SEUIL_VALIDATION_HUMAINE,
    Chemins,
    charger_env,
)
from src.database import BaseFactures, DoublonDetecte, FactureEnBase, sha256_fichier
from src.extractor import FactureExtraite, extraire_facture
from src.extractor import derniere_erreur as derniere_erreur_ia
from src.normalisation import (
    cle_numero,
    forme_juridique,
    identite_fournisseur,
    meme_entite,
    nettoyer_brut,
    normaliser_fournisseur,
)
from src.securite_chemins import CheminDangereux, verifier_chemins_travail
from src.verrou import Verrou, VerrouOccupe

logger = logging.getLogger("pipeline")

#: Compatibilite avec les tests et les appels existants.
LONGUEUR_FOURNISSEUR_FICHIER = fichiers.LONGUEUR_FOURNISSEUR_FICHIER
LONGUEUR_NUMERO_FICHIER = fichiers.LONGUEUR_NUMERO_FICHIER
LONGUEUR_DOSSIER_FOURNISSEUR = fichiers.LONGUEUR_DOSSIER_FOURNISSEUR

#: Callback de suivi : recoit un Evenement a chaque action du pipeline.
Suivi = Callable[["Evenement"], None]


# ---------------------------------------------------------------------------
# Journalisation
# ---------------------------------------------------------------------------
def configurer_journalisation(verbose: bool = False) -> None:
    securite_logs.configurer_journalisation(
        LOG_DIR / "pipeline.log",
        console=sys.stdout is not None,
        niveau=logging.DEBUG if verbose else logging.INFO,
    )


# ---------------------------------------------------------------------------
# Resultats de l'execution
# ---------------------------------------------------------------------------
@dataclass
class Evenement:
    """Une action racontable a l'utilisateur (journal de l'interface)."""

    nature: str  # "progression" | "facture" | "doublon" | "anomalie" | "erreur" | "info"
    fichier: str = ""
    fournisseur: str = ""
    numero: str = ""
    date: str = ""
    montant_ttc: float | None = None
    message: str = ""
    index: int = 0
    total: int = 0
    #: Vrai pendant un essai a blanc : l'action est decrite, pas executee.
    simulation: bool = False
    #: Vrai si la facture attend une decision humaine dans l'interface.
    a_valider: bool = False


@dataclass
class Bilan:
    archives: list[str] = field(default_factory=list)
    doublons: list[str] = field(default_factory=list)
    ecartes: list[str] = field(default_factory=list)
    a_verifier: list[str] = field(default_factory=list)
    #: Factures mises en attente de validation humaine (PDF dans `A_VERIFIER/`).
    a_valider: list[str] = field(default_factory=list)
    erreurs: list[str] = field(default_factory=list)
    evenements: list[Evenement] = field(default_factory=list)
    #: Totaux des factures rangees pendant ce tri (avoirs comptes en negatif),
    #: pour les afficher dans l'interface a la fin du traitement.
    total_ht: float = 0.0
    total_tva: float = 0.0
    total_ttc: float = 0.0
    #: Vrai quand le tri etait un essai a blanc : rien n'a ete ecrit.
    simulation: bool = False
    #: Problemes non bloquants, mais visibles dans l'interface.
    avertissements: list[str] = field(default_factory=list)
    #: Vrai quand l'utilisateur a demande l'arret du tri en cours.
    arrete: bool = False
    #: Dossier de sauvegarde cree pendant ce tri, a copier apres le verrou.
    sauvegarde_creee: Path | None = None
    #: Instantane immuable prepare sous le verrou pour la copie externe.
    sauvegarde_copie: Path | None = None
    sauvegarde_copie_nom: str = ""
    #: Nombre de PDF effectivement lus pendant ce tri (avoirs differes compris).
    fichiers_lus: int = 0
    #: Rapport JSON du tri, pour l'actualiser apres les copies externes.
    rapport_execution: Path | None = None

    @property
    def nb_a_valider(self) -> int:
        """Factures mises en attente de validation humaine."""
        return len(self.a_valider)

    @property
    def nb_a_verifier(self) -> int:
        """PDF restés dans `A_VERIFIER/` sans fiche de validation."""
        return len(self.a_verifier)

    def resume(self) -> str:
        return (
            f"{len(self.archives)} facture(s) archivee(s), "
            f"{len(self.doublons)} doublon(s) ignore(s), "
            f"{len(self.ecartes)} document(s) ecarte(s) (devis / bon de livraison), "
            f"{self.nb_a_verifier} fichier(s) a verifier, "
            f"{self.nb_a_valider} en attente de validation, "
            f"{len(self.erreurs)} erreur(s)"
        )

    def en_dict(self) -> dict:
        return {
            "factures": len(self.archives),
            "doublons": len(self.doublons),
            "ecartes": len(self.ecartes),
            "a_verifier": self.nb_a_verifier,
            "a_valider": self.nb_a_valider,
            "erreurs": len(self.erreurs),
            "total_ht": round(self.total_ht, 2),
            "total_tva": round(self.total_tva, 2),
            "total_ttc": round(self.total_ttc, 2),
            "simulation": self.simulation,
            "arrete": self.arrete,
            "avertissements": list(self.avertissements),
            "evenements": [asdict(evenement) for evenement in self.evenements],
        }


@dataclass
class Simulation:
    """Ce qu'un tri aurait fait, sans rien ecrire nulle part.

    Les deux ensembles evitent de compter deux fois la meme facture quand elle
    est presente deux fois dans le dossier d'arrivee.
    """

    empreintes: set[str] = field(default_factory=set)
    cles: set[tuple[str, str, str]] = field(default_factory=set)
    identites: set[tuple[str, str, str]] = field(default_factory=set)
    #: Factures et avoirs acceptes pendant l'essai, pour controler les avoirs.
    factures: list[FactureExtraite] = field(default_factory=list)
    avoirs: list[FactureExtraite] = field(default_factory=list)


def _notifier(bilan: Bilan, suivi: Suivi | None, evenement: Evenement) -> None:
    """Enregistre l'evenement dans le bilan et le pousse vers l'interface."""
    evenement.simulation = bilan.simulation
    bilan.evenements.append(evenement)
    if suivi is None:
        return
    try:
        suivi(evenement)
    except Exception:  # une interface defaillante ne doit pas casser le tri
        logger.debug("Callback de suivi en erreur", exc_info=True)


# ---------------------------------------------------------------------------
# Utilitaires fichiers
# ---------------------------------------------------------------------------
def _chemin_libre(dossier: Path, nom: str) -> Path:
    """Retourne un chemin non utilise dans `dossier` (suffixe __2, __3, ...)."""
    return fichiers.chemin_libre(dossier, nom)


def _slug_court(nom: str, maximum: int) -> str:
    """Nom sur pour le disque, borne a `maximum` caracteres."""
    return fichiers.slug_court(nom, maximum)


def _nom_archive(facture: FactureExtraite, fournisseur_normalise: str) -> str:
    """AAAA-MM-JJ_FOURNISSEUR_NUMERO.pdf, sans caractere interdit."""
    return fichiers.nom_archive(
        facture.date_facture, fournisseur_normalise, facture.numero_facture
    )


def _ajouter_avertissement(bilan: Bilan, message: str) -> None:
    """Ajoute un avertissement une seule fois (un classeur ouvert echoue souvent)."""
    if message and message not in bilan.avertissements:
        bilan.avertissements.append(message)


def _deplacer(pdf: Path, destination: Path) -> bool:
    """Deplace un fichier ; un echec est signale sans arreter le tri."""
    try:
        shutil.move(str(pdf), str(destination))
        return True
    except OSError as exc:
        logger.error("Deplacement impossible (%s) : %s", pdf.name, exc)
        return False


def _ecrire_anomalie(
    pdf: Path,
    chemins: Chemins,
    titre: str,
    details: list[str],
    action: list[str] | None = None,
) -> Path | None:
    """Deplace le PDF dans le dossier A_VERIFIER avec un .txt expliquant l'anomalie."""
    try:
        chemins.a_verifier.mkdir(parents=True, exist_ok=True)
        destination = _chemin_libre(chemins.a_verifier, pdf.name)
    except OSError as exc:
        logger.error("Dossier A_VERIFIER inaccessible (%s) : %s", pdf.name, exc)
        return None
    if not _deplacer(pdf, destination):
        return None

    rapport = destination.with_name(destination.stem + "_ANOMALIE.txt")
    actions = action or [
        "corriger la facture chez le fournisseur, puis replacer le PDF",
        "corrige dans le dossier d'arrivee et relancer le tri.",
    ]
    contenu = [
        f"Fichier   : {pdf.name}",
        f"Anomalie  : {titre}",
        "",
        "Details :",
        *[f"  - {detail}" for detail in details],
        "",
        f"Action : {actions[0]}",
        *actions[1:],
    ]
    try:
        rapport.write_text("\n".join(contenu) + "\n", encoding="utf-8")
    except OSError as exc:
        logger.warning("Rapport d'anomalie non ecrit (%s) : %s", rapport.name, exc)
    # Le journal reprend le motif exact, ligne par ligne, pour chaque fichier.
    logger.warning("A VERIFIER : %s — %s", pdf.name, titre)
    for detail in details:
        logger.warning("A VERIFIER : %s — %s", pdf.name, detail)
    return destination


#: Types de document qui ne sont jamais comptabilises, avec leur libelle.
TYPES_ECARTES = {
    "devis": "devis",
    "bon_de_livraison": "bon de livraison",
    "conditions": "conditions generales / notice",
}

#: Seuls les documents de ces types sont comptabilises. Tout autre type
#: (notamment « autre ») part dans A_VERIFIER au lieu d'etre accepte.
TYPES_COMPTABLES = {"facture", "avoir"}

#: Mots d'un nom de fichier qui designent des conditions generales, une notice
#: ou une politique : jamais une facture. Les reconnaitre avant l'analyse evite
#: de payer un appel d'IA (et plusieurs minutes d'attente) pour rien.
MOTS_NON_COMPTABLES = (
    "CONDITIONS GENERALES",
    "CONDITIONS DE VENTE",
    "TERMS AND CONDITIONS",
    "POLITIQUE DE CONFIDENTIALITE",
    "MENTIONS LEGALES",
)


def _document_non_comptable(pdf: Path) -> bool:
    """Vrai pour un fichier dont le nom annonce des conditions ou une notice."""
    nom = nettoyer_brut(pdf.stem)
    return any(mot in nom for mot in MOTS_NON_COMPTABLES)


def _ecarter_document(pdf: Path, chemins: Chemins, type_document: str) -> Path:
    """Deplace un devis / bon de livraison dans documents_ecartes/.

    Aucun Excel, aucune base, aucun export comptable n'est touche.
    """
    try:
        chemins.ecartes.mkdir(parents=True, exist_ok=True)
        destination = _chemin_libre(chemins.ecartes, pdf.name)
    except OSError as exc:
        logger.error("Dossier des documents ecartes inaccessible (%s) : %s", pdf.name, exc)
        return pdf
    _deplacer(pdf, destination)
    logger.info(
        "ECARTE : %s — %s, deplace dans %s (pas une facture)",
        pdf.name,
        TYPES_ECARTES.get(type_document, "document"),
        chemins.ecartes.name,
    )
    return destination


def _ecarter_doublon(pdf: Path, chemins: Chemins, motif: str) -> Path:
    """Deplace un doublon dans doublons_ignores/ (aucun Excel modifie)."""
    try:
        chemins.doublons.mkdir(parents=True, exist_ok=True)
        destination = _chemin_libre(chemins.doublons, pdf.name)
    except OSError as exc:
        logger.error("Dossier des doublons inaccessible (%s) : %s", pdf.name, exc)
        return pdf
    _deplacer(pdf, destination)
    logger.warning("DOUBLON ignore : %s -> %s", pdf.name, motif)
    return destination


def _montant_texte(montant: float) -> str:
    """2 500,00 (espace insecable ordinaire pour les messages)."""
    return f"{montant:,.2f}".replace(",", " ").replace(".", ",")


def _signaler_doublon_en_attente(
    bilan: Bilan, suivi: Suivi | None, pdf: Path, facture: FactureExtraite
) -> None:
    """Compte un PDF deja en attente comme doublon ignore."""
    bilan.doublons.append(pdf.name)
    _notifier(
        bilan,
        suivi,
        Evenement(
            "doublon",
            fichier=pdf.name,
            fournisseur=normaliser_fournisseur(facture.fournisseur_brut),
            numero=facture.numero_facture,
            message="Déjà en attente de validation (doublon ignoré)",
        ),
    )


def _mettre_a_valider(
    pdf: Path,
    base: BaseFactures,
    bilan: Bilan,
    suivi: Suivi | None,
    chemins: Chemins,
    facture: FactureExtraite,
    empreinte: str,
    source: str,
    *,
    titre: str,
    details: list[str],
    motifs: list[str],
    message: str,
    action: list[str] | None = None,
) -> None:
    """Place une facture lisible dans A_VERIFIER et l'inscrit en attente.

    Le PDF et le rapport `.txt` restent dans `A_VERIFIER/` comme avant. La
    ligne en attente permet de valider, corriger ou refuser la facture depuis
    l'interface sans la comptabiliser automatiquement.
    """
    avoir = bool(facture.est_un_avoir or facture.type_document == "avoir")
    type_comptable = "AVOIR" if avoir else "FACTURE"
    doublon = (
        base.facture_a_valider_par_sha(empreinte) is not None
        or base.facture_a_valider_par_entite(
            facture.fournisseur_brut, facture.numero_facture, type_comptable
        )
        is not None
    )
    if doublon:
        _ecarter_doublon(pdf, chemins, "deja en attente de validation")
        _signaler_doublon_en_attente(bilan, suivi, pdf, facture)
        return

    destination = _ecrire_anomalie(pdf, chemins, titre, details, action=action)
    enregistree = False
    if destination is None:
        message += " — le PDF n'a pas pu être déplacé dans « À vérifier »."
    else:
        try:
            base.enregistrer_a_valider(
                facture,
                empreinte=empreinte,
                source=source,
                fichier_source=pdf.name,
                motifs=motifs,
                fichier_archive=str(destination.resolve()),
            )
            enregistree = True
            message += " — en attente de validation"
        except DoublonDetecte:
            logger.warning("Mise en attente ignoree (doublon) : %s", pdf.name)
            try:
                destination.with_name(
                    destination.stem + "_ANOMALIE.txt"
                ).unlink(missing_ok=True)
            except OSError:
                logger.debug("Rapport d'anomalie non supprime : %s", destination)
            _ecarter_doublon(destination, chemins, "deja en attente de validation")
            _signaler_doublon_en_attente(bilan, suivi, pdf, facture)
            return
        except Exception:
            logger.exception("Mise en attente impossible pour %s", pdf.name)
            message += (
                " — fiche de validation non créée ; utilisez « Réessayer ces factures »."
            )

    if enregistree:
        bilan.a_valider.append(pdf.name)
    else:
        bilan.a_verifier.append(pdf.name)
    _notifier(
        bilan,
        suivi,
        Evenement(
            "anomalie",
            fichier=pdf.name,
            fournisseur=normaliser_fournisseur(facture.fournisseur_brut),
            numero=facture.numero_facture,
            message=message,
            a_valider=enregistree,
        ),
    )


# ---------------------------------------------------------------------------
# Etape 1 : Gmail
# ---------------------------------------------------------------------------
def etape_gmail(
    actif: bool,
    chemins: Chemins,
    depuis: str = "",
    erreurs: list[str] | None = None,
) -> int:
    if not actif:
        logger.info("Gmail desactive (option --sans-gmail) : depot manuel uniquement.")
        return 0
    try:
        return len(gmail_fetcher.recuperer_factures(chemins.entree, depuis=depuis))
    except Exception as exc:  # jamais bloquant, mais visible dans le bilan
        logger.error("Recuperation Gmail interrompue : %s", exc)
        if erreurs is not None:
            erreurs.append(f"Gmail : {exc}")
        return 0


def etape_outlook(
    actif: bool,
    chemins: Chemins,
    depuis: str = "",
    erreurs: list[str] | None = None,
) -> int:
    """Recupere les PDF de la boite Outlook connectee (lecture seule).

    Rien n'est marque comme lu : les messages restent intacts dans la boite.
    Une erreur de connexion est journalisee sans interrompre le pipeline.
    """
    if not actif:
        logger.info("Outlook desactive (option --sans-outlook).")
        return 0
    if not outlook_fetcher.est_configure() or not outlook_fetcher.est_connecte():
        logger.info("Aucune boite Outlook connectee : recuperation ignoree.")
        return 0
    try:
        return len(outlook_fetcher.recuperer_factures(chemins.entree, depuis=depuis))
    except Exception as exc:  # jamais bloquant, mais visible dans le bilan
        logger.error("Recuperation Outlook interrompue : %s", exc)
        if erreurs is not None:
            erreurs.append(f"Outlook : {exc}")
        return 0


# ---------------------------------------------------------------------------
# Etape 2 : archives .zip
# ---------------------------------------------------------------------------
def etape_zip(chemins: Chemins) -> int:
    """Decompresse les archives Agiris deposees dans le dossier d'arrivee."""
    archives = sorted(chemins.entree.glob("*.zip"))
    if not archives:
        return 0

    extraits = 0
    for archive in archives:
        try:
            with zipfile.ZipFile(archive) as conteneur:
                for membre in conteneur.infolist():
                    if membre.is_dir():
                        continue
                    nom = Path(membre.filename).name
                    if not nom.lower().endswith(EXT_PDF):
                        continue
                    contenu = conteneur.read(membre)
                    if not contenu.startswith(b"%PDF"):
                        continue
                    destination = _chemin_libre(chemins.entree, nom)
                    destination.write_bytes(contenu)
                    extraits += 1
                    logger.info("Extrait de %s : %s", archive.name, destination.name)
            chemins.archives_zip.mkdir(parents=True, exist_ok=True)
            shutil.move(str(archive), str(_chemin_libre(chemins.archives_zip, archive.name)))
        except (zipfile.BadZipFile, OSError) as exc:
            logger.error("Archive illisible %s : %s", archive.name, exc)
    if extraits:
        logger.info("%d PDF extrait(s) d'archives .zip.", extraits)
    return extraits


# ---------------------------------------------------------------------------
# Etape 3-4 : extraction et controle mathematique
# ---------------------------------------------------------------------------
#: Borne de plausibilite pour refuser une lecture aberrante de l'IA.
DATE_MINIMUM = date(2000, 1, 1)


def _limite_future() -> date:
    """Aujourd'hui + 1 an, sans erreur au 29 fevrier."""
    aujourd = date.today()
    try:
        return aujourd.replace(year=aujourd.year + 1)
    except ValueError:
        return date(aujourd.year + 1, 2, 28)


def controler_facture(facture: FactureExtraite) -> list[str]:
    """Retourne la liste des anomalies bloquantes (vide si la facture est saine)."""
    anomalies: list[str] = []
    if not facture.numero_facture.strip():
        anomalies.append("Numéro de facture absent")
    if not facture.fournisseur_brut.strip():
        anomalies.append("Fournisseur absent")
    elif normaliser_fournisseur(facture.fournisseur_brut) == "INCONNU":
        anomalies.append("Fournisseur illisible (INCONNU)")
    if not facture.date_facture.strip():
        anomalies.append("Date de facture absente")
    else:
        try:
            jour = date.fromisoformat(facture.date_facture)
        except ValueError:
            anomalies.append("Date de facture illisible")
        else:
            if jour < DATE_MINIMUM or jour > _limite_future():
                anomalies.append(
                    f"Date de facture hors limites ({DATE_MINIMUM.isoformat()} "
                    f"à {_limite_future().isoformat()}) : {facture.date_facture}"
                )
    if facture.montant_ttc == 0 and facture.montant_ht == 0:
        anomalies.append("Montants HT et TTC tous les deux nuls")
    anomalies.extend(
        tva.anomalies_facture(
            facture.montant_ht,
            facture.montant_tva_total,
            facture.montant_ttc,
            facture.ventilation_tva,
        )
    )

    type_lu = str(facture.type_document or "").strip().lower()
    if (type_lu == "avoir") != bool(facture.est_un_avoir):
        anomalies.append(
            "Type de document incohérent : « avoir » et le drapeau avoir "
            "doivent être vrais ensemble."
        )

    devise = str(getattr(facture, "devise", "EUR") or "EUR").strip().upper()
    if devise != "EUR":
        anomalies.append(
            f"Devise étrangère ({devise}) : seules les factures en euros sont comptabilisées."
        )
    if bool(getattr(facture, "autoliquidation", False)):
        anomalies.append(
            "Autoliquidation (TVA due par le client) : ce régime n'est pas géré, "
            "vérifiez cette facture manuellement."
        )

    return anomalies


def _controler_avoir(
    facture: FactureExtraite,
    fournisseur_normalise: str,
    base: BaseFactures,
    simulation: Simulation | None = None,
) -> tuple[FactureEnBase | FactureExtraite | None, list[str]]:
    """Retrouve la facture d'origine d'un avoir et controle l'avoir.

    Returns:
        (facture d'origine, anomalies). Les anomalies sont vides quand l'avoir
        peut etre enregistre et rattache a la facture d'origine.
    """
    if not facture.est_un_avoir:
        return None, []
    numero_origine = (facture.numero_facture_origine or "").strip()
    if not numero_origine:
        return None, [
            "Aucune facture d'origine n'est citée sur l'avoir.",
            "Vérifiez le numéro de la facture d'origine sur le document, "
            "puis replacez le PDF dans le dossier d'arrivée.",
        ]
    origine: FactureEnBase | FactureExtraite | None = base.facture_origine(
        facture.fournisseur_brut, numero_origine
    )
    if origine is None and base.collision_ambigue_numero(
        facture.fournisseur_brut, numero_origine, "FACTURE"
    ):
        return None, [
            f"La facture d'origine n° {numero_origine} ne porte pas de forme "
            "juridique (SAS, SARL...), mais l'avoir en porte une.",
            "Vérifiez qu'il s'agit du même fournisseur, puis replacez "
            "l'avoir dans le dossier d'arrivée.",
        ]
    if origine is None and simulation is not None:
        cle = cle_numero(numero_origine)
        for candidate in simulation.factures:
            if (
                cle_numero(candidate.numero_facture) == cle
                and meme_entite(candidate.fournisseur_brut, facture.fournisseur_brut)
                and not (
                    not forme_juridique(candidate.fournisseur_brut)
                    and forme_juridique(facture.fournisseur_brut)
                )
            ):
                origine = candidate
                break
    if origine is None:
        return None, [
            f"Aucune facture d'origine n° {numero_origine} n'a été trouvée "
            f"pour {fournisseur_normalise}.",
            "Enregistrez d'abord la facture d'origine, puis replacez "
            "l'avoir dans le dossier d'arrivée.",
        ]

    avoirs: list[FactureEnBase | FactureExtraite] = []
    if isinstance(origine, FactureEnBase):
        avoirs.extend(base.avoirs_lies(origine.id))
    if simulation is not None:
        cle_origine = cle_numero(origine.numero_facture)
        for avoir_simule in simulation.avoirs:
            if (
                cle_numero(avoir_simule.numero_facture_origine or "") == cle_origine
                and meme_entite(avoir_simule.fournisseur_brut, origine.fournisseur_brut)
            ):
                avoirs.append(avoir_simule)
    return origine, tva.anomalies_avoir(facture, origine, avoirs)


def _mettre_avoir_de_cote(
    pdf: Path,
    chemins: Chemins,
    bilan: Bilan,
    suivi: Suivi | None,
    fournisseur_normalise: str,
    numero: str,
    origine: FactureEnBase | FactureExtraite | None,
    anomalies: list[str],
    simulation: bool,
) -> None:
    """Envoie un avoir sans facture d'origine, ou incoherent, dans A_VERIFIER."""
    titre = (
        "Avoir sans facture d'origine"
        if origine is None
        else "Avoir incohérent avec sa facture d'origine"
    )
    if not simulation:
        action = (
            [
                "enregistrer la facture d'origine, puis replacer l'avoir dans",
                "le dossier d'arrivee et relancer le tri.",
            ]
            if origine is None
            else [
                "corriger l'avoir ou vérifier ses montants avec la facture",
                "d'origine, puis replacer le PDF dans le dossier d'arrivée.",
            ]
        )
        _ecrire_anomalie(
            pdf,
            chemins,
            titre,
            [
                *anomalies,
                "L'avoir n'est pas comptabilisé tant que la facture d'origine "
                "n'est pas vérifiée.",
            ],
            action=action,
        )
    bilan.a_verifier.append(pdf.name)
    _notifier(
        bilan,
        suivi,
        Evenement(
            "anomalie",
            fichier=pdf.name,
            fournisseur=fournisseur_normalise,
            numero=numero,
            message=f"{titre} — placé dans « À vérifier »",
        ),
    )


def _verifier_avoir(
    pdf: Path,
    facture: FactureExtraite,
    fournisseur_normalise: str,
    base: BaseFactures,
    chemins: Chemins,
    bilan: Bilan,
    suivi: Suivi | None,
    simulation: Simulation | None,
    differe: list[tuple[Path, FactureExtraite, str]] | None,
    source: str,
) -> tuple[bool, FactureEnBase | FactureExtraite | None]:
    """Controle un avoir avant enregistrement.

    Returns:
        (ecarte, origine). `ecarte` est vrai quand l'avoir est envoye dans
        A_VERIFIER ou garde pour la fin du lot (facture d'origine pas encore
        enregistree).
    """
    origine, anomalies = _controler_avoir(
        facture, fournisseur_normalise, base, simulation
    )
    if not anomalies:
        return False, origine
    if origine is None and differe is not None:
        # La facture d'origine peut etre plus loin dans le meme lot : l'avoir
        # est repris apres le traitement de tous les PDF, sans etre relu.
        differe.append((pdf, facture, source))
        return True, None
    _mettre_avoir_de_cote(
        pdf,
        chemins,
        bilan,
        suivi,
        fournisseur_normalise,
        facture.numero_facture,
        origine,
        anomalies,
        simulation is not None,
    )
    return True, None


def _archiver_depuis_valeurs(
    pdf: Path,
    fournisseur_normalise: str,
    date_facture: str,
    numero_facture: str,
    chemins: Chemins,
) -> tuple[Path, str]:
    """Renomme et deplace le PDF dans <dossier de rangement>/<FOURNISSEUR>/."""
    dossier = Path(chemins.archives) / fichiers.slug_court(
        fournisseur_normalise, fichiers.LONGUEUR_DOSSIER_FOURNISSEUR
    )
    dossier.mkdir(parents=True, exist_ok=True)
    destination = fichiers.chemin_libre(
        dossier, fichiers.nom_archive(date_facture, fournisseur_normalise, numero_facture)
    )
    shutil.move(str(pdf), str(destination))
    try:
        relatif = destination.relative_to(Path(chemins.archives).parent).as_posix()
    except ValueError:
        relatif = destination.as_posix()
    logger.info("ARCHIVE : %s -> %s", pdf.name, relatif)
    return destination.resolve(), relatif


def _archiver(
    pdf: Path, facture: FactureExtraite, fournisseur_normalise: str, chemins: Chemins
) -> tuple[Path, str]:
    return _archiver_depuis_valeurs(
        pdf,
        fournisseur_normalise,
        facture.date_facture,
        facture.numero_facture,
        chemins,
    )


def _archive_manquante(facture: FactureEnBase, chemins: Chemins) -> bool:
    """Vrai si la ligne n'a pas de PDF range, ou si son chemin ne mene a rien."""
    if not str(facture.fichier_archive or "").strip():
        return True
    chemin = fichiers.resoudre_archive(facture.fichier_archive, chemins.archives)
    return chemin is None or not chemin.is_file()


def _rattacher_archive(
    pdf: Path,
    base: BaseFactures,
    existante: FactureEnBase,
    chemins: Chemins,
    bilan: Bilan,
    suivi: Suivi | None,
) -> None:
    """Rattache le PDF d'un doublon a la ligne existante au lieu de l'ignorer."""
    try:
        destination, relatif = _archiver_depuis_valeurs(
            pdf,
            existante.fournisseur_normalise,
            existante.date_facture,
            existante.numero_facture,
            chemins,
        )
        try:
            base.definir_archive(existante.id, str(destination))
        except Exception:
            logger.exception("Chemin du PDF non enregistre pour la facture existante")
            try:
                shutil.move(str(destination), str(pdf))
            except OSError:
                logger.exception("PDF non remis dans le dossier d'arrivee")
            bilan.erreurs.append(pdf.name)
            _notifier(
                bilan,
                suivi,
                Evenement(
                    "erreur",
                    fichier=pdf.name,
                    message=(
                        "Le PDF a été rangé, mais son chemin n'a pas pu être "
                        "enregistré ; il a été remis en attente."
                    ),
                ),
            )
            return
    except OSError as exc:
        logger.error("PDF non rattache a la facture existante : %s", exc)
        bilan.erreurs.append(pdf.name)
        _notifier(
            bilan,
            suivi,
            Evenement(
                "erreur",
                fichier=pdf.name,
                message="Le PDF n'a pas pu être rangé avec la facture déjà enregistrée.",
            ),
        )
        return
    except Exception as exc:
        logger.exception("Chemin du PDF non enregistre pour la facture existante : %s", exc)
        bilan.erreurs.append(pdf.name)
        _notifier(
            bilan,
            suivi,
            Evenement(
                "erreur",
                fichier=pdf.name,
                message="Le PDF est rangé, mais son chemin n'a pas pu être enregistré.",
            ),
        )
        return
    bilan.archives.append(relatif)
    _notifier(
        bilan,
        suivi,
        Evenement(
            "info",
            fichier=pdf.name,
            fournisseur=existante.fournisseur_normalise,
            numero=existante.numero_facture,
            message="PDF rattaché à une facture déjà enregistrée",
        ),
    )


def _mettre_a_jour_tableaux(base: BaseFactures, chemins: Chemins) -> str | None:
    """Reecrit les deux classeurs juste apres l'ajout d'une facture.

    Returns:
        Un avertissement visible si un classeur est ouvert dans Excel, sinon None.
    """
    try:
        excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    except Exception as exc:
        logger.warning(
            "Tableau Excel non reecrit pour l'instant (%s) : nouvel essai a la fin du tri.",
            exc,
        )
        return (
            "Les tableaux Excel n'ont pas pu être mis à jour (fichier ouvert ?). "
            "Ils seront réessayés à la fin du tri."
        )
    return None


def traiter_pdf(
    pdf: Path,
    base: BaseFactures,
    bilan: Bilan,
    chemins: Chemins,
    utiliser_ia: bool = True,
    fournisseur_ia: str = "gemini",
    cle_api: str | None = None,
    suivi: Suivi | None = None,
    simulation: Simulation | None = None,
    extraction: tuple[FactureExtraite, str] | None = None,
    differe: list[tuple[Path, FactureExtraite, str]] | None = None,
) -> None:
    """Traite un PDF de bout en bout selon les regles du pipeline.

    Avec `simulation`, le fichier est lu et controle normalement, mais rien
    n'est deplace, ecrit en base ou ajoute aux tableaux : le bilan decrit
    seulement ce qui se serait passe.
    `extraction` evite de relire un PDF deja analyse (avoir repris en fin de
    lot). `differe` recoit les avoirs dont la facture d'origine peut encore
    arriver dans le meme lot.
    """
    mode = simulation is not None
    try:
        empreinte = sha256_fichier(pdf)
    except OSError as exc:
        logger.error("Lecture impossible de %s : %s", pdf.name, exc)
        bilan.erreurs.append(pdf.name)
        _notifier(bilan, suivi, Evenement("erreur", fichier=pdf.name, message=str(exc)))
        return

    # Conditions generales et notices : ce ne sont jamais des factures, inutile
    # de les envoyer a l'IA (cela ralentissait fortement le tri).
    if _document_non_comptable(pdf):
        if not mode:
            _ecarter_document(pdf, chemins, "conditions")
        bilan.ecartes.append(pdf.name)
        _notifier(
            bilan,
            suivi,
            Evenement(
                "ecarte",
                fichier=pdf.name,
                message="Conditions générales / notice : écarté, non comptabilisé",
            ),
        )
        return

    # Verrou 1 : le fichier binaire a deja ete traite.
    existante_sha = base.facture_par_sha(empreinte)
    attente_sha = base.facture_a_valider_par_sha(empreinte)
    deja_vu = (
        existante_sha is not None
        or attente_sha is not None
        or (simulation is not None and empreinte in simulation.empreintes)
    )
    if deja_vu:
        # Un doublon dont la ligne n'a pas de PDF range est repare : le PDF
        # est range et la ligne existante est mise a jour, pas ignoree.
        if not mode and existante_sha is not None and _archive_manquante(
            existante_sha, chemins
        ):
            _rattacher_archive(pdf, base, existante_sha, chemins, bilan, suivi)
            return
        motif = f"empreinte SHA-256 identique ({empreinte[:16]}...)"
        if not mode:
            _ecarter_doublon(pdf, chemins, motif)
        bilan.doublons.append(pdf.name)
        _notifier(
            bilan,
            suivi,
            Evenement("doublon", fichier=pdf.name, message="Déjà enregistrée (doublon ignoré)"),
        )
        return

    if extraction is None:
        facture, source = extraire_facture(
            pdf,
            utiliser_ia=utiliser_ia,
            fournisseur_ia=fournisseur_ia,
            cle_api=cle_api,
        )
    else:
        facture, source = extraction
    if facture is None:
        details = ["Aucune donnée Factur-X exploitable dans ce PDF."]
        message_ia = ""
        if not utiliser_ia:
            details.append(
                "La lecture par l'IA était désactivée pour ce tri : le PDF n'a pas pu être lu."
            )
        else:
            details.append(
                f"L'IA ({fournisseur_ia}) n'a pas réussi à lire le PDF "
                "(réponse vide, refusée ou illisible)."
            )
            # Le detail n'est pertinent que pour Gemini : une erreur Claude ne
            # doit pas afficher un ancien message Gemini.
            message_ia = (
                derniere_erreur_ia()
                if str(fournisseur_ia).strip().lower() == "gemini"
                else ""
            )
            if message_ia:
                details.append(message_ia)
            details.append(
                "La cause technique exacte figure juste au-dessus dans ce journal."
            )
        details.append(
            "Vérifiez la lisibilité du PDF ou la clé d'accès enregistrée dans les réglages."
        )
        if not mode:
            _ecrire_anomalie(pdf, chemins, "Extraction impossible", details)
        bilan.a_verifier.append(pdf.name)
        _notifier(
            bilan,
            suivi,
            Evenement(
                "anomalie",
                fichier=pdf.name,
                message=(
                    "Lecture impossible — placée dans « À vérifier »"
                    + (f" : {message_ia}" if message_ia else "")
                ),
            ),
        )
        return

    # Devis et bons de livraison : ecartes avant tout controle comptable.
    type_document = (facture.type_document or "facture").strip().lower()
    if type_document in TYPES_ECARTES:
        if not mode:
            _ecarter_document(pdf, chemins, type_document)
        bilan.ecartes.append(pdf.name)
        _notifier(
            bilan,
            suivi,
            Evenement(
                "ecarte",
                fichier=pdf.name,
                fournisseur=normaliser_fournisseur(facture.fournisseur_brut),
                numero=facture.numero_facture,
                message=(
                    f"{TYPES_ECARTES[type_document].capitalize()} : "
                    "écarté, non comptabilisé"
                ),
            ),
        )
        return

    if type_document not in TYPES_COMPTABLES:
        details = [
            f"Type de document lu : {type_document or 'inconnu'}.",
            "Seules les factures et les avoirs sont comptabilisés.",
            "Vérifiez ce document avant de le replacer dans le dossier d'arrivée.",
        ]
        message_type = "Type de document non comptable"
        if mode:
            bilan.a_verifier.append(pdf.name)
            _notifier(
                bilan,
                suivi,
                Evenement(
                    "anomalie",
                    fichier=pdf.name,
                    fournisseur=normaliser_fournisseur(facture.fournisseur_brut),
                    numero=facture.numero_facture,
                    message=f"{message_type} — placé dans « À vérifier »",
                ),
            )
        else:
            _mettre_a_valider(
                pdf,
                base,
                bilan,
                suivi,
                chemins,
                facture,
                empreinte,
                source,
                titre="Type de document à vérifier",
                details=details,
                motifs=[
                    f"Type de document lu : {type_document or 'inconnu'} : "
                    "seules les factures et les avoirs sont comptabilisés."
                ],
                message=message_type,
            )
        return

    anomalies = controler_facture(facture)
    anomalies.extend(
        identite.controler(facture, base.identites_fournisseur(facture.fournisseur_brut))
    )
    if anomalies:
        motif = anomalies[0].rstrip(".")
        if len(anomalies) > 1:
            motif += " (et autres)"
        message_anomalie = f"Anomalie détectée : {motif}"
        if mode:
            bilan.a_verifier.append(pdf.name)
            _notifier(
                bilan,
                suivi,
                Evenement(
                    "anomalie",
                    fichier=pdf.name,
                    fournisseur=normaliser_fournisseur(facture.fournisseur_brut),
                    numero=facture.numero_facture,
                    message=f"{message_anomalie} — placée dans « À vérifier »",
                ),
            )
        else:
            _mettre_a_valider(
                pdf,
                base,
                bilan,
                suivi,
                chemins,
                facture,
                empreinte,
                source,
                titre="Contrôle de la facture",
                details=anomalies,
                motifs=anomalies,
                message=message_anomalie,
            )
        return

    # Verrou 2 : meme couple (fournisseur normalise, numero, type).
    fournisseur_normalise = normaliser_fournisseur(facture.fournisseur_brut)
    type_comptable = (
        "AVOIR"
        if facture.est_un_avoir or type_document == "avoir"
        else "FACTURE"
    )
    if (
        base.facture_a_valider_par_entite(
            facture.fournisseur_brut, facture.numero_facture, type_comptable
        )
        is not None
    ):
        if not mode:
            _ecarter_doublon(
                pdf,
                chemins,
                f"facture {facture.numero_facture!r} déjà en attente de validation",
            )
        bilan.doublons.append(pdf.name)
        _notifier(
            bilan,
            suivi,
            Evenement(
                "doublon",
                fichier=pdf.name,
                fournisseur=fournisseur_normalise,
                numero=facture.numero_facture,
                message="Déjà en attente de validation (doublon ignoré)",
            ),
        )
        return
    if mode:
        assert simulation is not None
        cle = (fournisseur_normalise, facture.numero_facture, type_comptable)
        cle_num = cle_numero(facture.numero_facture)
        if simulation.identites:
            deja_simule = any(
                cle_numero(numero_existant) == cle_num
                and type_existant == type_comptable
                and meme_entite(identite_existante, facture.fournisseur_brut)
                for identite_existante, numero_existant, type_existant in simulation.identites
            )
        else:
            deja_simule = cle in simulation.cles
        existante_simulee = base.facture_par_entite(
            facture.fournisseur_brut, facture.numero_facture, type_comptable
        )
        if existante_simulee is not None and base.collision_ambigue(facture):
            bilan.a_verifier.append(pdf.name)
            _notifier(
                bilan,
                suivi,
                Evenement(
                    "anomalie",
                    fichier=pdf.name,
                    fournisseur=fournisseur_normalise,
                    numero=facture.numero_facture,
                    message="Ancienne facture ambiguë — placée dans « À vérifier »",
                ),
            )
            return
        if existante_simulee is not None or deja_simule:
            bilan.doublons.append(pdf.name)
            _notifier(
                bilan,
                suivi,
                Evenement(
                    "doublon",
                    fichier=pdf.name,
                    fournisseur=fournisseur_normalise,
                    numero=facture.numero_facture,
                    message="Déjà enregistrée (doublon ignoré)",
                ),
            )
            return
        ecarte, _ = _verifier_avoir(
            pdf,
            facture,
            fournisseur_normalise,
            base,
            chemins,
            bilan,
            suivi,
            simulation,
            differe,
            source,
        )
        if ecarte:
            return
        if not (facture.est_un_avoir or type_document == "avoir") and (
            facture.montant_ttc > SEUIL_VALIDATION_HUMAINE
        ):
            bilan.a_verifier.append(pdf.name)
            _notifier(
                bilan,
                suivi,
                Evenement(
                    "anomalie",
                    fichier=pdf.name,
                    fournisseur=fournisseur_normalise,
                    numero=facture.numero_facture,
                    message=(
                        f"Montant élevé ({_montant_texte(facture.montant_ttc)} €) "
                        "— validation humaine requise"
                    ),
                ),
            )
            return
        if facture.est_un_avoir:
            simulation.avoirs.append(facture)
        else:
            simulation.factures.append(facture)
        simulation.cles.add(cle)
        simulation.identites.add(
            (
                identite_fournisseur(facture.fournisseur_brut),
                facture.numero_facture,
                type_comptable,
            )
        )
        simulation.empreintes.add(empreinte)
        relatif = _nom_archive(facture, fournisseur_normalise)
    else:
        existante_cle = base.facture_par_entite(
            facture.fournisseur_brut, facture.numero_facture, type_comptable
        )
        if existante_cle is not None:
            if base.collision_ambigue(facture):
                details = [
                    "Une ancienne facture porte le même numéro sans forme "
                    "juridique (SAS, SARL...).",
                    "Validez-la si c'est une entité distincte, ou refusez-la si "
                    "c'est un doublon.",
                ]
                _mettre_a_valider(
                    pdf,
                    base,
                    bilan,
                    suivi,
                    chemins,
                    facture,
                    empreinte,
                    source,
                    titre="Ancienne facture ambiguë",
                    details=details,
                    motifs=[
                        "Ancienne facture sans forme juridique (SAS, SARL...) "
                        "portant le même numéro : validez si c'est une entité "
                        "distincte, refusez si c'est un doublon."
                    ],
                    message="Ancienne facture ambiguë",
                )
                return
            if _archive_manquante(existante_cle, chemins):
                _rattacher_archive(pdf, base, existante_cle, chemins, bilan, suivi)
                return
            _ecarter_doublon(
                pdf,
                chemins,
                f"facture {facture.numero_facture!r} deja enregistree",
            )
            bilan.doublons.append(pdf.name)
            _notifier(
                bilan,
                suivi,
                Evenement(
                    "doublon",
                    fichier=pdf.name,
                    fournisseur=fournisseur_normalise,
                    numero=facture.numero_facture,
                    message="Déjà enregistrée (doublon ignoré)",
                ),
            )
            return
        ecarte, origine = _verifier_avoir(
            pdf,
            facture,
            fournisseur_normalise,
            base,
            chemins,
            bilan,
            suivi,
            None,
            differe,
            source,
        )
        if ecarte:
            return
        if not (facture.est_un_avoir or type_document == "avoir") and (
            facture.montant_ttc > SEUIL_VALIDATION_HUMAINE
        ):
            montant = _montant_texte(facture.montant_ttc)
            seuil = _montant_texte(SEUIL_VALIDATION_HUMAINE)
            _mettre_a_valider(
                pdf,
                base,
                bilan,
                suivi,
                chemins,
                facture,
                empreinte,
                source,
                titre="Validation humaine requise",
                details=[
                    f"Montant TTC lu : {montant} €.",
                    f"Seuil de validation humaine : {seuil} €.",
                    "Vérifiez la facture, puis validez-la, corrigez-la ou refusez-la "
                    "dans l'application.",
                ],
                motifs=[
                    f"Montant élevé ({montant} €, plus de {seuil} €) : "
                    "vérifiez la facture avant de la comptabiliser."
                ],
                message=f"Montant élevé ({montant} €) — validation humaine requise",
                action=[
                    "vérifier la facture dans l'application : la valider, la corriger "
                    "ou la refuser."
                ],
            )
            return
        try:
            identifiant = base.enregistrer(
                facture,
                empreinte=empreinte,
                source=source,
                fichier_source=pdf.name,
                facture_origine_id=(
                    origine.id if isinstance(origine, FactureEnBase) else None
                ),
            )
        except DoublonDetecte as exc:
            # Course rare entre deux executions : on retente la reparation
            # silencieuse avant de classer le PDF en doublon.
            existante = base.facture_par_sha(empreinte) or base.facture_par_entite(
                facture.fournisseur_brut, facture.numero_facture, type_comptable
            )
            if existante is not None and _archive_manquante(existante, chemins):
                _rattacher_archive(pdf, base, existante, chemins, bilan, suivi)
                return
            _ecarter_doublon(pdf, chemins, exc.motif)
            bilan.doublons.append(pdf.name)
            _notifier(
                bilan,
                suivi,
                Evenement(
                    "doublon",
                    fichier=pdf.name,
                    fournisseur=fournisseur_normalise,
                    numero=facture.numero_facture,
                    message="Déjà enregistrée (doublon ignoré)",
                ),
            )
            return
        except Exception as exc:
            logger.error("Enregistrement impossible pour %s : %s", pdf.name, exc)
            bilan.erreurs.append(pdf.name)
            _notifier(bilan, suivi, Evenement("erreur", fichier=pdf.name, message=str(exc)))
            return

        try:
            destination, relatif = _archiver(pdf, facture, fournisseur_normalise, chemins)
        except OSError as exc:
            # Disque plein, dossier protege ou nom trop long : la facture est
            # retiree de la base et le PDF reste dans le dossier d'arrivee,
            # pour etre repris au tri suivant au lieu de bloquer tout le tri.
            logger.error("Rangement impossible pour %s : %s", pdf.name, exc)
            try:
                base.supprimer(identifiant)
            except Exception:
                logger.debug("Facture %s non retiree de la base", identifiant, exc_info=True)
                _ajouter_avertissement(
                    bilan,
                    "Une facture n'a pas pu être retirée de la base après un échec de rangement. "
                    "Vérifiez la liste avant de continuer.",
                )
            bilan.erreurs.append(pdf.name)
            _notifier(
                bilan,
                suivi,
                Evenement(
                    "erreur",
                    fichier=pdf.name,
                    message="Rangement impossible : la facture reste dans le dossier d'arrivée.",
                ),
            )
            return
        try:
            base.definir_archive(identifiant, str(destination))
        except Exception:
            logger.exception("Chemin d'archive non enregistre pour %s", pdf.name)
            _ajouter_avertissement(
                bilan,
                "Le PDF est rangé, mais son chemin n'a pas pu être enregistré. "
                "Il sera rattaché au prochain tri.",
            )

    bilan.archives.append(relatif)
    signe = -1.0 if facture.est_un_avoir else 1.0
    bilan.total_ht += signe * abs(facture.montant_ht)
    bilan.total_tva += signe * abs(facture.montant_tva_total)
    bilan.total_ttc += signe * abs(facture.montant_ttc)
    avertissement_tableaux = None
    if not mode:
        # L'utilisateur voit son tableau se remplir facture par facture.
        avertissement_tableaux = _mettre_a_jour_tableaux(base, chemins)
        if avertissement_tableaux:
            _ajouter_avertissement(bilan, avertissement_tableaux)
    _notifier(
        bilan,
        suivi,
        Evenement(
            "facture",
            fichier=pdf.name,
            fournisseur=fournisseur_normalise,
            numero=facture.numero_facture,
            date=facture.date_facture,
            montant_ttc=abs(facture.montant_ttc),
            message=(
                "Rangée ; tableaux Excel à resynchroniser"
                if avertissement_tableaux
                else "Rangée et ajoutée aux tableaux Excel"
            ),
        ),
    )


# ---------------------------------------------------------------------------
# Orchestrateur
# ---------------------------------------------------------------------------
def _executer_sans_verrou(
    avec_gmail: bool = True,
    avec_ia: bool = True,
    avec_outlook: bool = True,
    chemins: Chemins | None = None,
    fournisseur_ia: str = "gemini",
    cle_api: str | None = None,
    suivi: Suivi | None = None,
    simulation: bool = False,
    depuis: str = "",
    arret: threading.Event | None = None,
) -> Bilan:
    """Execute le pipeline. Avec `simulation`, rien n'est ecrit ni deplace."""
    charger_env()
    chemins = chemins or Chemins.par_defaut()
    # Meme porte d'entree que la fenetre : un chemin personnel ou protege
    # est refuse avant toute creation de dossier ou d'archive.
    verifier_chemins_travail(chemins)
    if not simulation:
        # Un essai a blanc ne cree meme pas de dossier manquant.
        chemins.creer()
    bilan = Bilan()
    bilan.simulation = simulation
    essai = Simulation() if simulation else None

    def arret_demande() -> bool:
        """Marque le bilan et previent l'interface une seule fois."""
        if arret is None or not arret.is_set():
            return False
        if not bilan.arrete:
            bilan.arrete = True
            logger.info("Tri arrete a la demande de l'utilisateur.")
            _notifier(
                bilan,
                suivi,
                Evenement(
                    "info",
                    message=(
                        "Tri arrêté à votre demande. Les factures déjà traitées "
                        "restent enregistrées."
                    ),
                ),
            )
        return True

    if arret_demande():
        return bilan

    logger.info(
        "=== Demarrage du pipeline comptable%s ===",
        " (simulation)" if simulation else "",
    )

    if simulation:
        # Un essai a blanc ne telecharge rien et ne deplace aucune archive :
        # il analyse uniquement les PDF deja poses dans le dossier d'arrivee.
        logger.info("Mode simulation : boites et archives ZIP laissees intactes.")
    else:
        erreurs_boites: list[str] = []
        nb_gmail = etape_gmail(avec_gmail, chemins, depuis, erreurs_boites)
        if nb_gmail:
            logger.info("%d PDF recupere(s) depuis Gmail.", nb_gmail)
        if arret_demande():
            return bilan
        nb_outlook = etape_outlook(avec_outlook, chemins, depuis, erreurs_boites)
        if nb_outlook:
            logger.info("%d PDF recupere(s) depuis Outlook.", nb_outlook)
        # Une boite illisible ne bloque pas le tri, mais l'utilisateur doit le
        # voir dans le journal et dans les avertissements du bilan.
        for erreur_boite in erreurs_boites:
            _ajouter_avertissement(bilan, erreur_boite)
            _notifier(
                bilan,
                suivi,
                Evenement("erreur", message=erreur_boite),
            )
        if arret_demande():
            return bilan
        etape_zip(chemins)
        if arret_demande():
            return bilan

    pdfs = sorted(
        p for p in chemins.entree.glob("*") if p.is_file() and p.suffix.lower() == EXT_PDF
    )
    if not pdfs:
        logger.info("Aucun PDF a traiter dans %s.", chemins.entree)
    else:
        logger.info("%d PDF a traiter.", len(pdfs))

    base = BaseFactures(chemins.base_db)
    total = len(pdfs)
    differes: list[tuple[Path, FactureExtraite, str]] = []
    for index, pdf in enumerate(pdfs, start=1):
        if arret_demande():
            break
        bilan.fichiers_lus += 1
        _notifier(
            bilan,
            suivi,
            Evenement("progression", fichier=pdf.name, index=index, total=total),
        )
        traiter_pdf(
            pdf,
            base,
            bilan,
            chemins,
            utiliser_ia=avec_ia,
            fournisseur_ia=fournisseur_ia,
            cle_api=cle_api,
            suivi=suivi,
            simulation=essai,
            differe=differes,
        )

    # Un avoir peut arriver avant sa facture dans le meme lot : il est repris
    # une fois toutes les factures du lot traitees, sans relire le PDF.
    for pdf, facture, source in differes:
        if arret_demande():
            break
        traiter_pdf(
            pdf,
            base,
            bilan,
            chemins,
            utiliser_ia=avec_ia,
            fournisseur_ia=fournisseur_ia,
            cle_api=cle_api,
            suivi=suivi,
            simulation=essai,
            extraction=(facture, source),
        )

    # L'utilisateur a pu cliquer sur « Arrêter » pendant la dernière facture,
    # ou alors qu'aucun PDF n'était présent. Le bilan doit rester honnête.
    arret_demande()

    if simulation:
        logger.info(
            "Mode simulation : aucun fichier deplace, aucune facture ajoutee, "
            "tableaux et dossier comptable inchanges."
        )
    else:
        # Les classeurs sont deja tenus a jour apres chaque facture ; on les
        # reecrit une derniere fois depuis l'etat final de la base (utile si un
        # classeur etait ouvert dans Excel pendant le tri). Un classeur encore
        # verrouille ne doit pas transformer un tri reussi en echec.
        try:
            excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
        except Exception as exc:
            logger.warning(
                "Tableaux Excel non reecrits a la fin du tri (%s) : "
                "fermez le classeur puis relancez un tri.",
                exc,
            )
            _ajouter_avertissement(
                bilan,
                "Les tableaux Excel n'ont pas pu être mis à jour à la fin du tri. "
                "Fermez-les puis relancez un tri.",
            )

        # Le dossier du comptable est regenere automatiquement, sans aucune action.
        try:
            resultat_export = export_comptable.preparer(base, chemins)
            avertissements = resultat_export.get("avertissements", [])
            if isinstance(avertissements, (list, tuple)):
                for avertissement in avertissements:
                    _ajouter_avertissement(bilan, str(avertissement))
        except Exception:
            logger.exception("Dossier comptable impossible a preparer")
            _ajouter_avertissement(
                bilan,
                "Le dossier du comptable n'a pas pu être entièrement mis à jour. "
                "Les anciens fichiers sont conservés.",
            )

        # Controle periodique des PDF archives : un PDF tronque ne doit pas
        # servir de justificatif. Le rapport est visible dans les avertissements.
        try:
            rapport_archives = verification_pdf.controler_periodiquement(base, chemins)
            anomalies_archives = (
                rapport_archives["anomalies"]
                if rapport_archives is not None
                else verification_pdf.anomalies_enregistrees(chemins)
            )
            for anomalie in anomalies_archives:
                _ajouter_avertissement(bilan, str(anomalie))
        except Exception:
            logger.exception("Verification periodique des archives impossible")
            _ajouter_avertissement(
                bilan,
                "Le contrôle des PDF archivés n'a pas pu être terminé.",
            )

        # Copie de securite hebdomadaire : elle ne bloque jamais le tri.
        try:
            resultat_sauvegarde = sauvegarde.si_besoin(
                chemins, chemins.sauvegardes
            )
            bilan.sauvegarde_creee = resultat_sauvegarde
            if resultat_sauvegarde is not None:
                bilan.sauvegarde_copie_nom = resultat_sauvegarde.name
                bilan.sauvegarde_copie, echec_preparation = (
                    sauvegarde.preparer_copie(resultat_sauvegarde, chemins)
                )
                if echec_preparation:
                    _ajouter_avertissement(bilan, echec_preparation)
            if resultat_sauvegarde is None and sauvegarde.dernier_echec:
                _ajouter_avertissement(bilan, sauvegarde.dernier_echec)
        except Exception:
            logger.exception("Sauvegarde hebdomadaire impossible")
            _ajouter_avertissement(
                bilan,
                "La sauvegarde automatique n'a pas pu être créée. "
                "Utilisez « Sauvegarder maintenant » et vérifiez le dossier sauvegardes.",
            )

        permissions.proteger_fichiers(chemins)

    logger.info("=== Termine : %s ===", bilan.resume())
    return bilan


def executer(
    avec_gmail: bool = True,
    avec_ia: bool = True,
    avec_outlook: bool = True,
    chemins: Chemins | None = None,
    fournisseur_ia: str = "gemini",
    cle_api: str | None = None,
    suivi: Suivi | None = None,
    simulation: bool = False,
    depuis: str = "",
    arret: threading.Event | None = None,
) -> Bilan:
    """Execute le pipeline sous le verrou d'exploitation unique.

    La copie externe de la sauvegarde se fait apres ce verrou : un disque lent
    ne bloque ni le tri suivant ni une sauvegarde.
    """
    chemins = chemins or Chemins.par_defaut()
    # Valider avant de prendre le verrou : un chemin refuse ne doit creer
    # aucun fichier, pas meme le fichier de verrou.
    verifier_chemins_travail(chemins)
    # Une correction interrompue doit etre reparee avant le premier tri.
    try:
        correction_avoir.reprendre(chemins)
    except Exception as exc:
        raise RuntimeError(
            "Une correction interrompue n'a pas pu être restaurée au démarrage."
        ) from exc
    with Verrou("operations", chemins.verrou):
        try:
            bilan = _executer_sans_verrou(
                avec_gmail=avec_gmail,
                avec_ia=avec_ia,
                avec_outlook=avec_outlook,
                chemins=chemins,
                fournisseur_ia=fournisseur_ia,
                cle_api=cle_api,
                suivi=suivi,
                simulation=simulation,
                depuis=depuis,
                arret=arret,
            )
        except Exception as exc:
            # Un tri interrompu par une erreur laisse quand meme sa trace.
            if not simulation:
                try:
                    message_erreur = (
                        f"{type(exc).__name__}: {exc}"
                        if str(exc)
                        else type(exc).__name__
                    )
                    rapports.ecrire_rapport(
                        Bilan(), chemins, erreur=message_erreur
                    )
                except Exception:
                    logger.exception("Rapport d'execution non ecrit apres erreur")
            raise
        # Un rapport JSON par tri reel : il garde la trace de chaque passage.
        # Une erreur d'ecriture ne doit jamais transformer un tri reussi en echec.
        if not bilan.simulation:
            try:
                bilan.rapport_execution = rapports.ecrire_rapport(bilan, chemins)
            except Exception:
                logger.exception("Rapport d'execution non ecrit")
                _ajouter_avertissement(
                    bilan,
                    "Le rapport d'exécution n'a pas pu être écrit. "
                    "Vérifiez l'espace libre du disque.",
                )
    if bilan.sauvegarde_copie is not None:
        sauvegarde.demander_copie(
            bilan.sauvegarde_copie,
            chemins,
            bilan.sauvegarde_copie_nom,
        )
    return bilan


def main(argv: list[str] | None = None) -> int:
    analyseur = argparse.ArgumentParser(
        description="Tri automatique des factures fournisseurs (moto)."
    )
    analyseur.add_argument("--sans-gmail", action="store_true", help="ignorer la recuperation Gmail")
    analyseur.add_argument(
        "--sans-outlook", action="store_true", help="ignorer la recuperation Outlook"
    )
    analyseur.add_argument("--sans-ia", action="store_true", help="ne traiter que les PDF Factur-X")
    analyseur.add_argument(
        "--simulation",
        action="store_true",
        help="essai a blanc : rien n'est ecrit, deplace ni ajoute aux tableaux",
    )
    analyseur.add_argument("--verbose", action="store_true", help="journalisation detaillee")
    arguments = analyseur.parse_args(argv)

    configurer_journalisation(arguments.verbose)
    from src.settings import Reglages

    try:
        bilan = executer(
            avec_gmail=not arguments.sans_gmail,
            avec_outlook=not arguments.sans_outlook,
            avec_ia=not arguments.sans_ia,
            chemins=Reglages().chemins(),
            simulation=arguments.simulation,
        )
    except CheminDangereux as exc:
        logger.error("Configuration de dossiers refusee : %s", exc)
        return 1
    except VerrouOccupe as exc:
        logger.error("%s", exc)
        return 1
    except Exception as exc:  # garde-fou : le cron doit voir un code retour net
        logger.exception("Erreur fatale : %s", exc)
        return 1
    resultats_copie = sauvegarde.attendre_copies()
    echecs_copie = [
        str(resultat.get("message") or "")
        for resultat in resultats_copie
        if not resultat.get("ok")
    ]
    for message in echecs_copie:
        logger.warning("Copie externe : %s", message)
    if echecs_copie:
        return 2
    return 0 if not bilan.erreurs else 2


if __name__ == "__main__":
    raise SystemExit(main())
