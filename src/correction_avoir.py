"""Proposition et application volontaire de la correction d'un avoir.

La correction n'est jamais lancée par un tri, un rapport ou l'interface. Le
script ``corriger_avoir.py`` est en lecture seule par défaut. Pour écrire, il
faut demander explicitement ``--appliquer``, fournir la confirmation
``JE_CONFIRME`` et un dossier de sauvegarde vérifié qui contient encore la
ligne d'origine.
"""

from __future__ import annotations

import json
import logging
import os
import shutil
import sqlite3
import tempfile
import uuid
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Mapping, cast

from src import ecriture_atomique, excel_manager, export_comptable, migration, sauvegarde
from src.config import Chemins
from src.database import BaseFactures
from src.verrou import Verrou

logger = logging.getLogger(__name__)

CONFIRMATION = "JE_CONFIRME"
JOURNAL_DIR = ".corrections_avoir"
JOURNAL_VERSION = 1


class RecuperationImpossible(RuntimeError):
    """Une transaction terminee ou interrompue ne peut pas etre restauree."""


@dataclass(frozen=True)
class PropositionAvoir:
    """Valeurs lues et valeurs qui seraient écrites par la correction."""

    identifiant: int
    fournisseur: str
    fournisseur_normalise: str
    numero: str
    date_facture: str
    sha256: str
    actuel_ht: float
    actuel_tva: float
    actuel_ttc: float
    propose_ht: float
    propose_tva: float
    propose_ttc: float
    fichier_archive: str
    ventilation: tuple[dict[str, Any], ...]
    ventilation_proposee: tuple[dict[str, Any], ...]

    @property
    def deja_appliquee(self) -> bool:
        return self.actuel_ht >= 0 and self.actuel_tva >= 0 and self.actuel_ttc >= 0

    def resume(self) -> str:
        return (
            f"id {self.identifiant} | {self.fournisseur} | {self.numero} | "
            f"{self.date_facture} | actuel HT {self.actuel_ht:.2f} / "
            f"TVA {self.actuel_tva:.2f} / TTC {self.actuel_ttc:.2f} | "
            f"proposé HT {self.propose_ht:.2f} / TVA {self.propose_tva:.2f} / "
            f"TTC {self.propose_ttc:.2f}"
        )


def _ligne(chemins: Chemins, identifiant: int) -> sqlite3.Row:
    base = sqlite3.connect(f"file:{Path(chemins.base_db)}?mode=ro", uri=True)
    base.row_factory = sqlite3.Row
    try:
        ligne = base.execute("SELECT * FROM factures WHERE id = ?", (identifiant,)).fetchone()
    finally:
        base.close()
    if ligne is None:
        raise ValueError(f"Facture {identifiant} introuvable.")
    return ligne


def _ventilation(ligne: sqlite3.Row) -> list[dict[str, Any]]:
    try:
        valeur = json.loads(ligne["ventilation_json"] or "[]")
    except (TypeError, ValueError):
        return []
    if not isinstance(valeur, list):
        return []
    return [dict(detail) for detail in valeur if isinstance(detail, dict)]


def proposer(chemins: Chemins, identifiant: int = 1) -> PropositionAvoir:
    """Lit la ligne et calcule la proposition, sans aucune écriture."""
    ligne = _ligne(chemins, identifiant)
    if ligne["type"] != "AVOIR":
        raise ValueError(f"La facture {identifiant} n'est pas un avoir.")
    actuel = (
        round(float(ligne["montant_ht"]), 2),
        round(float(ligne["montant_tva_total"]), 2),
        round(float(ligne["montant_ttc"]), 2),
    )
    propose = tuple(abs(valeur) for valeur in actuel)
    ventilation = _ventilation(ligne)
    ventilation_proposee = [
        {
            **detail,
            "base_ht": abs(float(detail.get("base_ht", 0.0) or 0.0)),
            "montant_tva": abs(float(detail.get("montant_tva", 0.0) or 0.0)),
        }
        for detail in ventilation
    ]
    return PropositionAvoir(
        identifiant=identifiant,
        fournisseur=str(ligne["fournisseur"]),
        fournisseur_normalise=str(ligne["fournisseur_normalise"]),
        numero=str(ligne["numero_facture"]),
        date_facture=str(ligne["date_facture"]),
        sha256=str(ligne["sha256"]),
        actuel_ht=actuel[0],
        actuel_tva=actuel[1],
        actuel_ttc=actuel[2],
        propose_ht=propose[0],
        propose_tva=propose[1],
        propose_ttc=propose[2],
        fichier_archive=str(ligne["fichier_archive"] or ""),
        ventilation=tuple(ventilation),
        ventilation_proposee=tuple(ventilation_proposee),
    )


class _InstantaneFichiers:
    """Copie les fichiers qui peuvent etre modifies apres l'ecriture SQLite.

    La correction touche plusieurs fichiers (rapport, classeurs, dossier
    comptable). Un echec au milieu de ces ecritures ne peut pas etre annule par
    SQLite : cet instantane permet de remettre exactement l'etat precedent.
    """

    def __init__(
        self,
        chemins: list[Path | str],
        *,
        racine: Path | str | None = None,
    ) -> None:
        self._racine = (
            Path(racine)
            if racine is not None
            else Path(tempfile.mkdtemp(prefix="correction-avoir-"))
        )
        try:
            self._racine.mkdir(parents=True, exist_ok=True, mode=0o700)
            try:
                self._racine.chmod(0o700)
            except OSError:
                logger.debug("Permissions de l'instantane non modifiables", exc_info=True)
            self._dossier_copies = self._racine / "fichiers"
            self._dossier_copies.mkdir(parents=True, exist_ok=True, mode=0o700)
            try:
                self._dossier_copies.chmod(0o700)
            except OSError:
                logger.debug("Permissions des copies non modifiables", exc_info=True)
            self._sauvegardes: dict[Path, Path] = {}
            self._absents: list[Path] = []
            self._entrees: list[dict[str, Any]] = []
            deja_vus: set[Path] = set()
            for index, element in enumerate(chemins):
                chemin = Path(element).expanduser().resolve()
                if chemin in deja_vus:
                    continue
                deja_vus.add(chemin)
                present = chemin.exists()
                if present:
                    copie = self._dossier_copies / f"{index}_{chemin.name or 'racine'}"
                    if chemin.is_dir():
                        shutil.copytree(chemin, copie, symlinks=True)
                    else:
                        shutil.copy2(chemin, copie)
                    self._sauvegardes[chemin] = copie
                else:
                    self._absents.append(chemin)
                self._entrees.append(
                    {
                        "cible": str(chemin),
                        "present": present,
                        "copie": str(self._sauvegardes.get(chemin, "")),
                    }
                )
        except BaseException:
            shutil.rmtree(self._racine, ignore_errors=True)
            raise

    @classmethod
    def depuis_entrees(
        cls, racine: Path | str, entrees: list[dict[str, Any]]
    ) -> "_InstantaneFichiers":
        """Reconstruit un instantane depuis le journal persistant."""
        objet = cls([], racine=racine)
        dossier_copies = (objet._racine / "fichiers").resolve()
        for entree in entrees:
            cible = Path(str(entree["cible"])).expanduser().resolve()
            present = bool(entree.get("present"))
            if present:
                copie = Path(str(entree.get("copie") or "")).expanduser().resolve()
                if not copie.is_relative_to(dossier_copies):
                    raise ValueError(f"Copie hors de la transaction : {copie}")
                if not copie.exists():
                    raise ValueError(f"Copie de restauration introuvable : {copie}")
                objet._sauvegardes[cible] = copie
            else:
                objet._absents.append(cible)
            objet._entrees.append(
                {
                    "cible": str(cible),
                    "present": present,
                    "copie": str(copie) if present else "",
                }
            )
        return objet

    @property
    def chemin(self) -> Path:
        """Emplacement de l'instantane, a conserver si la restauration echoue."""
        return self._racine

    @property
    def entrees(self) -> list[dict[str, Any]]:
        """Description serialisable des fichiers sauvegardes."""
        return [dict(entree) for entree in self._entrees]

    @staticmethod
    def _restaurer_fichier(chemin: Path, copie: Path) -> None:
        """Remplace un fichier par une copie, sans supprimer l'ancien avant."""
        parent = chemin.parent
        parent.mkdir(parents=True, exist_ok=True)
        descripteur, nom = tempfile.mkstemp(
            prefix=f".{chemin.name}.restauration-", dir=parent
        )
        os.close(descripteur)
        temporaire = Path(nom)
        try:
            shutil.copy2(copie, temporaire)
            with temporaire.open("rb") as flux:
                os.fsync(flux.fileno())
            os.replace(temporaire, chemin)
            _fsync_dossier(parent)
        except BaseException:
            temporaire.unlink(missing_ok=True)
            raise

    @staticmethod
    def _restaurer_dossier(chemin: Path, copie: Path) -> None:
        """Prepare la copie puis echange le dossier, avec retour arriere."""
        parent = chemin.parent
        parent.mkdir(parents=True, exist_ok=True)
        mise_en_place = Path(
            tempfile.mkdtemp(prefix=f".{chemin.name}.restauration-", dir=parent)
        )
        nouveau = mise_en_place / "nouveau"
        ancien = mise_en_place / "ancien"
        deplace = False
        try:
            shutil.copytree(copie, nouveau, symlinks=True)
            if chemin.exists() or chemin.is_symlink():
                os.replace(chemin, ancien)
                deplace = True
            os.replace(nouveau, chemin)
        except BaseException:
            if deplace and (ancien.exists() or ancien.is_symlink()):
                try:
                    if chemin.exists() or chemin.is_symlink():
                        if chemin.is_dir():
                            shutil.rmtree(chemin)
                        else:
                            chemin.unlink()
                    os.replace(ancien, chemin)
                except BaseException as retour:
                    raise RuntimeError(
                        "Ancien dossier conserve dans "
                        f"{ancien} ; restauration impossible : {retour}"
                    ) from retour
            else:
                shutil.rmtree(mise_en_place, ignore_errors=True)
            raise
        else:
            shutil.rmtree(mise_en_place, ignore_errors=True)
            _fsync_dossier(parent)

    def restaurer(self) -> list[str]:
        """Remet les fichiers dans leur etat initial et retourne les erreurs."""
        erreurs: list[str] = []
        for chemin, copie in self._sauvegardes.items():
            try:
                if copie.is_dir():
                    self._restaurer_dossier(chemin, copie)
                else:
                    self._restaurer_fichier(chemin, copie)
            except BaseException as exc:
                erreurs.append(f"{chemin}: {exc}")
        for chemin in self._absents:
            try:
                if chemin.is_symlink() or chemin.is_file():
                    chemin.unlink()
                elif chemin.exists():
                    shutil.rmtree(chemin)
            except BaseException as exc:
                erreurs.append(f"{chemin}: {exc}")
        return erreurs

    def fermer(self) -> None:
        try:
            shutil.rmtree(self._racine)
        except OSError as exc:
            logger.warning("Nettoyage de l'instantane impossible (%s) : %s", self._racine, exc)


def _verifier_sauvegarde(
    proposition: PropositionAvoir, dossier_sauvegarde: Path | str
) -> Path:
    """Refuse une sauvegarde absente, invalide ou prise après la correction."""
    dossier = Path(dossier_sauvegarde)
    valide, raison = sauvegarde.verifier_manifeste(dossier)
    if not valide:
        raise ValueError(f"Sauvegarde préalable invalide : {raison}")
    try:
        with sauvegarde.ouvrir_base_sauvegarde(dossier) as base:
            copie = sqlite3.connect(f"file:{base}?mode=ro", uri=True)
            copie.row_factory = sqlite3.Row
            ligne = copie.execute(
                "SELECT * FROM factures WHERE id = ?", (proposition.identifiant,)
            ).fetchone()
            copie.close()
    except sqlite3.Error as exc:
        raise ValueError(f"Base de sauvegarde illisible : {exc}") from exc
    except Exception as exc:
        raise ValueError(f"Base de sauvegarde illisible : {exc}") from exc
    if ligne is None:
        raise ValueError("La sauvegarde ne contient pas la ligne à corriger.")
    attendu = (
        proposition.actuel_ht,
        proposition.actuel_tva,
        proposition.actuel_ttc,
    )
    if (
        ligne["type"] != "AVOIR"
        or ligne["fournisseur_normalise"] != proposition.fournisseur_normalise
        or ligne["numero_facture"] != proposition.numero
        or ligne["date_facture"] != proposition.date_facture
        or str(ligne["sha256"]) != proposition.sha256
        or round(float(ligne["montant_ht"]), 2) != attendu[0]
        or round(float(ligne["montant_tva_total"]), 2) != attendu[1]
        or round(float(ligne["montant_ttc"]), 2) != attendu[2]
        or str(ligne["fichier_archive"] or "") != proposition.fichier_archive
    ):
        raise ValueError(
            "La sauvegarde ne contient pas exactement la ligne actuelle : "
            "la correction est refusée."
        )
    return dossier


def _journal_root(chemins: Chemins) -> Path:
    """Dossier persistant des transactions, place a cote de la base."""
    return Path(chemins.base_db).expanduser().resolve().parent / JOURNAL_DIR


def _fsync_fichier(chemin: Path) -> None:
    """Force l'ecriture d'un fichier sur le disque, quand le systeme le permet."""
    try:
        with chemin.open("rb") as flux:
            os.fsync(flux.fileno())
    except OSError:
        pass


def _fsync_dossier(chemin: Path) -> None:
    """Force la creation/renommage d'une entree de dossier sur le disque."""
    try:
        descripteur = os.open(chemin, os.O_RDONLY)
    except OSError:
        return
    try:
        os.fsync(descripteur)
    except OSError:
        pass
    finally:
        os.close(descripteur)


def _synchroniser_arbre(chemin: Path) -> None:
    """Force les fichiers et les dossiers d'une copie sur le disque."""
    for element in chemin.rglob("*"):
        if element.is_file():
            _fsync_fichier(element)
        elif element.is_dir():
            _fsync_dossier(element)
    _fsync_dossier(chemin)


def _synchroniser_instantane(instantane: _InstantaneFichiers) -> None:
    """Rend les copies du journal durables avant d'ecrire la base."""
    for entree in instantane.entrees:
        if not entree["present"]:
            continue
        copie = Path(entree["copie"])
        if copie.is_dir():
            _synchroniser_arbre(copie)
        elif copie.is_file():
            _fsync_fichier(copie)
    _fsync_dossier(instantane.chemin / "fichiers")
    _fsync_dossier(instantane.chemin)
    _fsync_dossier(instantane.chemin.parent)


def _ecrire_journal(dossier: Path, donnees: Mapping[str, Any]) -> None:
    """Ecrit le journal en une seule fois, puis force son entree sur disque."""
    cible = dossier / "journal.json"
    ecriture_atomique.ecrire_texte(
        cible, json.dumps(dict(donnees), ensure_ascii=False, indent=2)
    )
    try:
        cible.chmod(0o600)
    except OSError:
        logger.debug("Permissions du journal non modifiables", exc_info=True)
    _fsync_fichier(cible)
    _fsync_dossier(dossier)
    _fsync_dossier(dossier.parent)
    # Le parent de `.corrections_avoir` est le dossier `data` : sans cette
    # synchronisation, le journal lui-meme peut disparaitre apres coupure.
    _fsync_dossier(dossier.parent.parent)


def _ligne_journal(ligne: sqlite3.Row) -> dict[str, Any]:
    """Copie serialisable de la ligne d'origine, sans secret."""
    return {
        "id": int(ligne["id"]),
        "montant_ht": ligne["montant_ht"],
        "montant_tva_total": ligne["montant_tva_total"],
        "montant_ttc": ligne["montant_ttc"],
        "ventilation_json": ligne["ventilation_json"],
    }


def _restaurer_ligne(
    chemins: Chemins, ligne: sqlite3.Row | Mapping[str, Any]
) -> None:
    """Remet une ligne SQLite dans l'etat exact lu avant la correction."""
    with sqlite3.connect(Path(chemins.base_db), timeout=5.0) as connexion:
        connexion.execute("PRAGMA busy_timeout = 5000")
        curseur = connexion.execute(
            """
            UPDATE factures
               SET montant_ht = ?, montant_tva_total = ?, montant_ttc = ?,
                   ventilation_json = ?
             WHERE id = ? AND type = 'AVOIR'
            """,
            (
                ligne["montant_ht"],
                ligne["montant_tva_total"],
                ligne["montant_ttc"],
                ligne["ventilation_json"],
                ligne["id"],
            ),
        )
        if curseur.rowcount != 1:
            raise RuntimeError("La ligne avoir n'a pas pu être restaurée.")


def reprendre(chemins: Chemins) -> list[str]:
    """Repare les corrections interrompues au demarrage.

    Le journal est ecrit avant la base. Au demarrage, une transaction encore
    preparee est donc toujours annulee : la ligne SQLite et les fichiers
    reviennent a leur etat precedent. Une transaction marquee terminee est
    seulement nettoyee. Aucun etat partiel n'est laisse au logiciel.

    Raises:
        RecuperationImpossible: si le journal ou une restauration est
        incomplet. Le dossier de transaction est alors conserve pour ne pas
        perdre les copies de secours.
    """
    racine = _journal_root(chemins)
    if not racine.is_dir():
        return []
    with Verrou("operations"):
        resultats: list[str] = []
        for dossier in sorted(racine.iterdir()):
            if not dossier.is_dir():
                continue
            journal = dossier / "journal.json"
            if not journal.is_file():
                # Le journal est ecrit avant la base. Sans journal, aucune
                # donnee SQLite n'a ete modifiee : ce dossier est une copie
                # orpheline d'un arret pendant la preparation.
                logger.warning("Transaction sans journal nettoyee : %s", dossier)
                try:
                    shutil.rmtree(dossier)
                except OSError as exc:
                    logger.warning("Nettoyage de la transaction impossible : %s", exc)
                continue
            try:
                donnees = json.loads(journal.read_text(encoding="utf-8"))
                if not isinstance(donnees, dict):
                    raise ValueError("journal invalide")
                if int(donnees.get("version", 0)) != JOURNAL_VERSION:
                    raise ValueError("version de journal inconnue")
                if Path(str(donnees.get("base_db", ""))).resolve() != Path(
                    chemins.base_db
                ).resolve():
                    raise ValueError("journal d'une autre base")
                etat = str(donnees.get("etat", ""))
                if etat in ("terminee", "recuperee"):
                    try:
                        shutil.rmtree(dossier)
                    except OSError as exc:
                        logger.warning("Nettoyage de la transaction impossible : %s", exc)
                    resultats.append(f"Transaction terminee nettoyee : {dossier.name}")
                    continue
                if etat != "preparee":
                    raise ValueError(f"etat de journal inconnu : {etat!r}")
                ligne = donnees.get("ligne")
                fichiers = donnees.get("fichiers")
                if not isinstance(ligne, dict) or not isinstance(fichiers, list):
                    raise ValueError("journal incomplet")

                # Un journal peut etre corrompu. La reprise ne doit jamais
                # restaurer un chemin arbitraire : uniquement les quatre
                # fichiers/dossiers de la correction, et le rapport.
                rapport = Path(
                    str(donnees.get("rapport", ""))
                ).expanduser().resolve()
                racine_projet = Path(
                    chemins.base_db
                ).expanduser().resolve().parent.parent
                if not rapport.is_relative_to(racine_projet):
                    raise ValueError("rapport hors du projet")
                if rapport.name != "RAPPORT_MIGRATION.txt" and not rapport.name.startswith(
                    "RAPPORT_"
                ):
                    raise ValueError("nom de rapport non autorise")
                autorises = {
                    Path(chemins.suivi_xlsx).expanduser().resolve(),
                    Path(chemins.tva_xlsx).expanduser().resolve(),
                    Path(chemins.comptable).expanduser().resolve(),
                    rapport,
                }
                cibles: set[Path] = set()
                for entree in fichiers:
                    if not isinstance(entree, dict) or "cible" not in entree:
                        raise ValueError("entree de journal invalide")
                    cible = Path(str(entree["cible"])).expanduser().resolve()
                    if cible not in autorises:
                        raise ValueError(f"cible de journal non autorisee : {cible}")
                    cibles.add(cible)
                requis = {
                    Path(chemins.suivi_xlsx).expanduser().resolve(),
                    Path(chemins.tva_xlsx).expanduser().resolve(),
                    Path(chemins.comptable).expanduser().resolve(),
                }
                if not requis.issubset(cibles):
                    raise ValueError("liste de fichiers du journal incomplete")

                instantane = _InstantaneFichiers.depuis_entrees(dossier, fichiers)
                erreurs: list[str] = []
                try:
                    _restaurer_ligne(chemins, ligne)
                except BaseException as exc:
                    erreurs.append(f"base: {exc}")
                erreurs.extend(instantane.restaurer())
                if erreurs:
                    raise RecuperationImpossible(
                        "Restauration impossible pour "
                        f"{dossier} : " + " | ".join(erreurs)
                    )
                donnees["etat"] = "recuperee"
                _ecrire_journal(dossier, donnees)
                try:
                    shutil.rmtree(dossier)
                except OSError as exc:
                    logger.warning("Nettoyage de la transaction impossible : %s", exc)
                resultats.append(f"Transaction restauree : {dossier.name}")
                logger.warning("Correction interrompue restauree : %s", dossier.name)
            except RecuperationImpossible:
                raise
            except Exception as exc:
                raise RecuperationImpossible(
                    f"Reprise impossible pour le journal {dossier} : {exc}"
                ) from exc
        return resultats


def appliquer(
    chemins: Chemins,
    dossier_sauvegarde: Path | str,
    *,
    identifiant: int = 1,
    confirmation: str = "",
    destination_rapport: Path | str | None = None,
) -> PropositionAvoir:
    """Applique la correction uniquement avec confirmation et sauvegarde.

    La fonction n'est pas appelée par l'application, le tri ou le rapport.
    Elle est réservée au script volontaire ``corriger_avoir.py``.
    """
    if str(confirmation).strip().upper() != CONFIRMATION:
        raise ValueError(
            f"Confirmation absente : utilisez --confirmation {CONFIRMATION}."
        )
    proposition = proposer(chemins, identifiant)
    if proposition.deja_appliquee:
        raise ValueError("Cet avoir est déjà écrit en positif : aucune correction.")
    dossier = _verifier_sauvegarde(proposition, dossier_sauvegarde)

    with Verrou("operations"):
        actuelle = proposer(chemins, identifiant)
        if actuelle != proposition:
            raise RuntimeError("La ligne a changé depuis la lecture : corrigez d'abord le conflit.")
        ligne_originale = _ligne(chemins, identifiant)
        cible_rapport = (
            Path(destination_rapport) if destination_rapport else migration.RAPPORT
        ).expanduser().resolve()
        racine_journal = _journal_root(chemins)
        racine_journal.mkdir(parents=True, exist_ok=True, mode=0o700)
        try:
            racine_journal.chmod(0o700)
        except OSError:
            logger.debug("Permissions du dossier de journal non modifiables", exc_info=True)
        dossier_transaction = racine_journal / f"correction-{uuid.uuid4().hex}"
        try:
            dossier_transaction.mkdir(parents=True, exist_ok=False, mode=0o700)
            try:
                dossier_transaction.chmod(0o700)
            except OSError:
                logger.debug("Permissions du journal non modifiables", exc_info=True)
            instantane = _InstantaneFichiers(
                [chemins.suivi_xlsx, chemins.tva_xlsx, chemins.comptable, cible_rapport],
                racine=dossier_transaction,
            )
            _synchroniser_instantane(instantane)
            donnees_journal: dict[str, Any] = {
                "version": JOURNAL_VERSION,
                "etat": "preparee",
                "transaction": dossier_transaction.name,
                "base_db": str(Path(chemins.base_db).expanduser().resolve()),
                "identifiant": identifiant,
                "ligne": _ligne_journal(ligne_originale),
                "rapport": str(cible_rapport),
                "fichiers": instantane.entrees,
                "cree_le": datetime.now().isoformat(timespec="seconds"),
            }
            _ecrire_journal(dossier_transaction, donnees_journal)
        except BaseException:
            shutil.rmtree(dossier_transaction, ignore_errors=True)
            raise

        try:
            with sqlite3.connect(Path(chemins.base_db), timeout=5.0) as connexion:
                connexion.execute("PRAGMA busy_timeout = 5000")
                curseur = connexion.execute(
                    """
                    UPDATE factures
                       SET montant_ht = ?, montant_tva_total = ?, montant_ttc = ?,
                           ventilation_json = ?
                     WHERE id = ? AND type = 'AVOIR'
                    """,
                    (
                        proposition.propose_ht,
                        proposition.propose_tva,
                        proposition.propose_ttc,
                        json.dumps(list(proposition.ventilation_proposee), ensure_ascii=False),
                        identifiant,
                    ),
                )
                if curseur.rowcount != 1:
                    raise RuntimeError("La ligne avoir n'a pas pu être corrigée.")

            # Le verrou couvre aussi les exports : aucun autre traitement ne peut
            # lire la base corrigée avant que les fichiers soient à jour.
            migration.ecrire_rapport_correction_avoir(
                chemins,
                dossier,
                identifiant=identifiant,
                avant=(proposition.actuel_ht, proposition.actuel_tva, proposition.actuel_ttc),
                apres=(proposition.propose_ht, proposition.propose_tva, proposition.propose_ttc),
                destination=cible_rapport,
            )
            base = BaseFactures(chemins.base_db)
            excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
            resultat_export = export_comptable.preparer(
                base, chemins, strict=True, signaler_sans_pdf=False
            )
            if (
                not resultat_export.get("ok")
                or not resultat_export.get("equilibre")
                or resultat_export.get("avertissements")
            ):
                details = "; ".join(
                    str(avertissement)
                    for avertissement in cast(
                        list[object], resultat_export.get("avertissements") or []
                    )
                )
                raise RuntimeError(
                    "Le dossier comptable n'a pas pu être généré complètement."
                    + (f" {details}" if details else "")
                )
            donnees_journal["etat"] = "terminee"
            _ecrire_journal(dossier_transaction, donnees_journal)
        except BaseException as exc:
            erreurs: list[str] = []
            try:
                _restaurer_ligne(chemins, ligne_originale)
            except BaseException as restauration:
                erreurs.append(f"base: {restauration}")
            erreurs.extend(instantane.restaurer())
            if erreurs:
                raise RuntimeError(
                    "La correction a échoué et la restauration est incomplète : "
                    + " | ".join(erreurs)
                    + f". Journal conservé dans {instantane.chemin}."
                ) from exc
            instantane.fermer()
            if isinstance(exc, (KeyboardInterrupt, SystemExit)):
                raise
            raise RuntimeError(
                "La correction a échoué après l'écriture. "
                "L'état précédent a été restauré."
            ) from exc
        else:
            instantane.fermer()
    logger.info("Avoir %s corrigé par le script volontaire.", identifiant)
    return proposition
