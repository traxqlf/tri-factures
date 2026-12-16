"""Sauvegardes hebdomadaires automatiques des donnees comptables.

A chaque tri (a la main ou par le tri automatique), si la derniere sauvegarde a
plus de sept jours, une copie de securite est creee dans `sauvegardes/` :

- `factures.db.enc` : copie coherente par l'API de sauvegarde SQLite ;
- `suivi_factures.xlsx.enc` et `calcul_tva.xlsx.enc` : les deux tableaux ;
- les ecritures comptables (`ecritures_fec.txt.enc`, `ecritures.csv.enc`) ;
- `config/fournisseurs.json.enc` et `config/dernier_tri_auto.json.enc` ;
- les PDF actifs de `archives_fournisseurs/` et ceux de
  `factures_annulees/`.

Chaque fichier est chiffre en AES-256-GCM (suffixe `.enc`) avec la cle
`config/cle_sauvegarde.bin`. Chaque sauvegarde porte un `MANIFESTE.json` avec
la taille, l'empreinte SHA-256 de chaque fichier et l'empreinte de la cle. Une
sauvegarde incomplete est refusee avant d'etre installee : l'ancienne copie du
jour n'est jamais remplacee par une copie coupee.

Les PDF actifs ne sont pas rechiffres a chaque sauvegarde : un PDF dont
l'empreinte n'a pas change est relie ou copie depuis la sauvegarde precedente.
L'empreinte du PDF d'origine est inscrite dans le manifeste et verifiee apres
dechiffrement.
"""

from __future__ import annotations

import hashlib
import json
import logging
import os
import queue
import shutil
import sqlite3
import tempfile
import threading
import time
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Callable, Iterator

from src import chiffrement_sauvegarde as coffre
from src import ecriture_atomique, permissions
from src.config import CONFIG_DIR, DATA_DIR, LOG_DIR, RACINE, SAUVEGARDES_DIR, Chemins
from src.securite_chemins import verifier_chemins_travail
from src.verrou import Verrou

logger = logging.getLogger(__name__)

#: Age maximal d'une sauvegarde avant d'en refaire une (en jours).
INTERVALLE_JOURS = 7

#: Nombre de sauvegardes conservees.
A_GARDER = 8

#: Sous-dossier cree dans le dossier choisi : le reste du dossier n'est jamais touche.
SOUS_DOSSIER_COPIE = "sauvegardes_factures"


@dataclass(frozen=True)
class DemandeCopie:
    """Une copie a faire en arriere-plan, avec son instantane deja pret."""

    source: Path
    chemins: Chemins
    nom: str
    racine: Path | None = None


_file_copies: queue.Queue[DemandeCopie] = queue.Queue()
_verrou_file_copies = threading.Lock()
_fil_copies: threading.Thread | None = None
_notificateur_copie: Callable[[dict[str, Any]], None] | None = None
_resultats_copies: list[dict[str, Any]] = []
_verrou_resultats_copies = threading.Lock()

#: Dernier message d'echec de `si_besoin`, pour l'afficher dans l'interface.
dernier_echec = ""


#: Fichiers des ecritures comptables, recopies sans les PDF ni les classeurs.
FICHIERS_COMPTABLES = ("ecritures_fec.txt", "ecritures.csv")

#: Suffixe des fichiers chiffres dans une sauvegarde.
SUFFIXE_CHIFFRE = ".enc"

#: Prefixe des PDF actifs dans une sauvegarde et dans l'arborescence restauree.
PREFIXE_ARCHIVES = "archives_fournisseurs"
PREFIXE_A_VERIFIER = "A_VERIFIER"

#: Chemins de restauration dans une arborescence d'application.
DOSSIERS_RESTAURATION = {
    "factures.db": "data/factures.db",
    "suivi_factures.xlsx": "data/suivi_factures.xlsx",
    "calcul_tva.xlsx": "data/calcul_tva.xlsx",
    "ecritures_fec.txt": "pour_mon_comptable/ecritures_fec.txt",
    "ecritures.csv": "pour_mon_comptable/ecritures.csv",
}

LISEZ_MOI = """SAUVEGARDE AUTOMATIQUE DU {jour}

Cette copie de securite est chiffree (AES-256-GCM). Elle contient :
  - factures.db.enc : toutes les factures enregistrees par le logiciel ;
  - suivi_factures.xlsx.enc et calcul_tva.xlsx.enc : vos deux tableaux ;
  - ecritures_fec.txt.enc et ecritures.csv.enc : les ecritures comptables ;
  - config/ : la liste des fournisseurs et le dernier tri automatique ;
  - archives_fournisseurs/ : les PDF actifs, classes par fournisseur ;
  - A_VERIFIER/ : les PDF en attente de validation humaine ;
  - factures_annulees/ : les PDF des factures annulees ;
  - MANIFESTE.json : la liste et l'empreinte de chaque fichier copie.

CE QUE VOUS POUVEZ FAIRE :
  1. Copier ce dossier sur une cle USB, une fois par mois.
  2. Garder aussi une copie de la cle « config/cle_sauvegarde.bin », dans un
     endroit separe et protege. Le bouton « Enregistrer une copie de la clé »
     du logiciel cree un fichier « cle_sauvegarde-AAAA-MM-JJ.bin ». Sans elle,
     la sauvegarde ne peut pas etre lue. Pour restaurer, remettez cette copie
     sous le nom « config/cle_sauvegarde.bin ».
  3. En cas de souci, suivre « docs/reprise.md » ou lancer :
       python restaurer_sauvegarde.py --sauvegarde <ce dossier> \
         --destination <dossier de restauration> --confirmation RESTAURER

Les PDF actifs sont restaures dans le dossier « archives_fournisseurs »
et les PDF en attente dans « A_VERIFIER ». Un PDF inchange n'est pas
rechiffre a chaque sauvegarde.
"""


# ---------------------------------------------------------------------------
# Lecture des sauvegardes existantes
# ---------------------------------------------------------------------------
def _dossier_du_jour(dossier: Path) -> date | None:
    """Date lue dans le nom « AAAA-MM-JJ » d'une sauvegarde."""
    try:
        return datetime.strptime(dossier.name, "%Y-%m-%d").date()
    except ValueError:
        return None


def _sauvegardes(dossier: Path | str | None = None) -> list[tuple[date, Path]]:
    """Sauvegardes valides, de la plus ancienne a la plus recente."""
    racine = Path(dossier) if dossier else SAUVEGARDES_DIR
    if not racine.is_dir():
        return []
    trouvees: list[tuple[date, Path]] = []
    for dossier_sauvegarde in racine.iterdir():
        if not dossier_sauvegarde.is_dir() or dossier_sauvegarde.name.startswith("."):
            continue
        jour = _dossier_du_jour(dossier_sauvegarde)
        if jour is not None:
            trouvees.append((jour, dossier_sauvegarde))
    return sorted(trouvees)


def _compter_fichiers(dossier: Path) -> int:
    try:
        return sum(1 for element in dossier.rglob("*") if element.is_file())
    except OSError:
        return 0


def _fichiers_pdf(dossier: Path | str) -> list[Path]:
    """PDF actifs d'un dossier d'archives, sans les archives ZIP."""
    racine = Path(dossier)
    if not racine.is_dir():
        return []
    try:
        return sorted(
            element
            for element in racine.rglob("*")
            if element.is_file() and element.suffix.lower() == ".pdf"
        )
    except OSError:
        return []


def _fichiers_attendus(chemins: Chemins) -> int:
    """Nombre de fichiers qui doivent etre copies depuis les sources presentes."""
    total = 1  # factures.db, copiee par l'API SQLite
    for fichier in (chemins.suivi_xlsx, chemins.tva_xlsx):
        if Path(fichier).is_file():
            total += 1
    for nom in FICHIERS_COMPTABLES:
        if (Path(chemins.comptable) / nom).is_file():
            total += 1
    for nom in ("fournisseurs.json", "dernier_tri_auto.json"):
        if (CONFIG_DIR / nom).is_file():
            total += 1
    annulees = Path(chemins.archives).parent / "factures_annulees"
    if annulees.is_dir():
        try:
            total += sum(1 for element in annulees.rglob("*") if element.is_file())
        except OSError:
            pass
    total += len(_fichiers_pdf(chemins.archives))
    total += len(_fichiers_pdf(chemins.a_verifier))
    total += 1  # LISEZ-MOI.txt
    return total


def derniere(dossier: Path | str | None = None) -> tuple[date | None, int]:
    """Date de la derniere sauvegarde et nombre de fichiers qu'elle contient."""
    trouvees = _sauvegardes(dossier)
    if not trouvees:
        return None, 0
    jour, dossier_sauvegarde = trouvees[-1]
    return jour, _compter_fichiers(dossier_sauvegarde)


def lister(dossier: Path | str | None = None) -> list[dict[str, Any]]:
    """Sauvegardes datees utilisables, de la plus recente a la plus ancienne.

    Une sauvegarde sans manifeste lisible n'est pas proposee : elle ne peut pas
    etre verifiee ni restauree avec les garanties actuelles.
    """
    propositions: list[dict[str, Any]] = []
    for jour, dossier_sauvegarde in reversed(_sauvegardes(dossier)):
        try:
            manifeste = json.loads(
                (dossier_sauvegarde / "MANIFESTE.json").read_text(encoding="utf-8")
            )
            fichiers = manifeste["fichiers"]
            if not isinstance(fichiers, list) or not fichiers:
                continue
            propositions.append(
                {
                    "date": jour.isoformat(),
                    "date_texte": jour.strftime("%d/%m/%Y"),
                    "chemin": str(dossier_sauvegarde.resolve()),
                    "fichiers": len(fichiers),
                    "chiffree": isinstance(manifeste.get("chiffrement"), dict),
                }
            )
        except (OSError, ValueError, KeyError, TypeError):
            continue
    return propositions


# ---------------------------------------------------------------------------
# Empreintes et manifeste
# ---------------------------------------------------------------------------
def empreinte(chemin: Path | str) -> str:
    """SHA-256 d'un fichier, lu par blocs."""
    digest = hashlib.sha256()
    with Path(chemin).open("rb") as flux:
        for bloc in iter(lambda: flux.read(1024 * 1024), b""):
            digest.update(bloc)
    return digest.hexdigest()


def empreinte_octets(contenu: bytes) -> str:
    """SHA-256 d'un contenu deja lu, par exemple une sauvegarde dechiffree."""
    return hashlib.sha256(contenu).hexdigest()


def ecrire_manifeste(
    dossier: Path | str,
    *,
    chiffrement: bool = False,
    sources: dict[str, str] | None = None,
) -> Path:
    """Ecrit la liste des fichiers copies, avec taille et empreinte.

    ``sources`` associe un chemin de sauvegarde a l'empreinte du PDF d'origine.
    Elle permet de verifier le contenu dechiffre, pas seulement le fichier
    chiffre.
    """
    racine = Path(dossier)
    fichiers: list[dict[str, Any]] = []
    for fichier in sorted(racine.rglob("*")):
        if not fichier.is_file() or fichier.name == "MANIFESTE.json":
            continue
        relatif = fichier.relative_to(racine).as_posix()
        entree: dict[str, Any] = {
            "chemin": relatif,
            "taille": fichier.stat().st_size,
            "sha256": empreinte(fichier),
        }
        source_sha = (sources or {}).get(relatif)
        if source_sha:
            entree["source_sha256"] = source_sha
        fichiers.append(entree)
    manifeste: dict[str, Any] = {
        "version": 1,
        "cree_le": datetime.now().isoformat(timespec="seconds"),
        "fichiers": fichiers,
    }
    if chiffrement:
        manifeste["chiffrement"] = {
            "algorithme": "AES-256-GCM",
            "cle_sha256": coffre.empreinte_cle(),
        }
    destination = racine / "MANIFESTE.json"
    ecriture_atomique.ecrire_texte(
        destination, json.dumps(manifeste, ensure_ascii=False, indent=2)
    )
    return destination


def _integrite_sqlite(chemin: Path) -> bool:
    try:
        base = sqlite3.connect(f"file:{chemin}?mode=ro", uri=True)
        try:
            resultat = base.execute("PRAGMA quick_check(1)").fetchone()
        finally:
            base.close()
    except sqlite3.Error:
        return False
    return bool(resultat and resultat[0] == "ok")


def _integrite_sqlite_octets(contenu: bytes) -> bool:
    """Verifie une base dechiffree en memoire, sans la laisser sur le disque."""
    descripteur, nom = tempfile.mkstemp(prefix="factures-verification-", suffix=".db")
    chemin = Path(nom)
    try:
        with os.fdopen(descripteur, "wb") as flux:
            flux.write(contenu)
        return _integrite_sqlite(chemin)
    finally:
        chemin.unlink(missing_ok=True)


def verifier_manifeste(dossier: Path | str) -> tuple[bool, str]:
    """Verifie chaque fichier et l'integrite de la base copiee."""
    racine = Path(dossier)
    manifeste = racine / "MANIFESTE.json"
    try:
        donnees = json.loads(manifeste.read_text(encoding="utf-8"))
        fichiers = donnees["fichiers"]
    except (OSError, ValueError, KeyError, TypeError) as exc:
        return False, f"Manifeste illisible : {exc}"

    if not isinstance(fichiers, list) or not fichiers:
        return False, "Le manifeste ne contient aucun fichier."

    chiffrement = donnees.get("chiffrement") if isinstance(donnees, dict) else None
    chiffre = isinstance(chiffrement, dict)
    if isinstance(chiffrement, dict):
        if str(chiffrement.get("algorithme") or "") != "AES-256-GCM":
            return False, "Algorithme de chiffrement inconnu."
        try:
            if str(chiffrement.get("cle_sha256") or "") != coffre.empreinte_cle():
                return False, (
                    "La clé de sauvegarde n'est pas celle qui a servi à chiffrer "
                    "cette copie."
                )
        except coffre.ErreurChiffrement as exc:
            return False, str(exc)

    racine_resolue = racine.resolve()
    for entree in fichiers:
        try:
            chemin = (racine / str(entree["chemin"])).resolve()
            if not chemin.is_relative_to(racine_resolue):
                return False, f"Chemin hors de la sauvegarde : {entree['chemin']}"
            if not chemin.is_file():
                return False, f"Fichier manquant : {entree['chemin']}"
            if chemin.stat().st_size != int(entree["taille"]):
                return False, f"Taille differente : {entree['chemin']}"
            if empreinte(chemin) != entree["sha256"]:
                return False, f"Empreinte differente : {entree['chemin']}"
            source_sha = str(entree.get("source_sha256") or "")
            chemin_entree = str(entree["chemin"])
            pdf_actif = (
                chemin_entree.startswith(f"{PREFIXE_ARCHIVES}/")
                or chemin_entree.startswith(f"{PREFIXE_A_VERIFIER}/")
            ) and chemin_entree.lower().endswith(f".pdf{SUFFIXE_CHIFFRE}")
            if pdf_actif and not source_sha:
                return False, f"Empreinte source absente : {entree['chemin']}"
            if source_sha:
                if not chiffre or not chemin.name.endswith(SUFFIXE_CHIFFRE):
                    return False, f"Empreinte source sans chiffrement : {entree['chemin']}"
                if empreinte_octets(coffre.dechiffrer_octets(chemin)) != source_sha:
                    return False, f"Empreinte source differente : {entree['chemin']}"
            if chemin.name == "factures.db" and not _integrite_sqlite(chemin):
                return False, "La copie SQLite est illisible ou incomplete."
            if chemin.name == "factures.db.enc":
                if not chiffre:
                    return False, "La base est chiffrée mais le manifeste ne l'indique pas."
                if not _integrite_sqlite_octets(coffre.dechiffrer_octets(chemin)):
                    return False, "La copie SQLite déchiffrée est illisible ou incomplète."
        except coffre.ErreurChiffrement as exc:
            return False, str(exc)
        except (OSError, KeyError, TypeError, ValueError) as exc:
            return False, f"Verification impossible : {exc}"
    return True, ""


@contextmanager
def ouvrir_base_sauvegarde(
    dossier: Path | str,
) -> Iterator[Path]:
    """Donne un chemin SQLite lisible, dechiffre si necessaire.

    La correction d'avoir ouvre une sauvegarde avant d'ecrire. Le fichier en
    clair est temporaire et supprime a la sortie du bloc.
    """
    racine = Path(dossier)
    base = racine / "factures.db"
    if base.is_file():
        yield base
        return
    chiffree = racine / f"factures.db{SUFFIXE_CHIFFRE}"
    if not chiffree.is_file():
        raise coffre.ErreurChiffrement("La sauvegarde ne contient pas factures.db.")
    with tempfile.TemporaryDirectory(prefix="factures-sauvegarde-") as temporaire:
        copie = Path(temporaire) / "factures.db"
        coffre.dechiffrer_vers(chiffree, copie)
        yield copie


def _cible_restauration(relatif: str) -> str | None:
    """Traduit un fichier de sauvegarde vers son emplacement d'application."""
    if relatif == "LISEZ-MOI.txt":
        return None
    if ".." in Path(relatif).parts:
        raise ValueError(f"Chemin interdit dans la sauvegarde : {relatif}")
    nu = relatif[: -len(SUFFIXE_CHIFFRE)] if relatif.endswith(SUFFIXE_CHIFFRE) else relatif
    if nu in DOSSIERS_RESTAURATION:
        return DOSSIERS_RESTAURATION[nu]
    if nu.startswith("config/") and len(nu.split("/")) == 2:
        return nu
    if nu.startswith(f"{PREFIXE_ARCHIVES}/") and nu.lower().endswith(".pdf"):
        return nu
    if nu.startswith(f"{PREFIXE_A_VERIFIER}/") and nu.lower().endswith(".pdf"):
        return nu
    if nu.startswith("factures_annulees/") and ".." not in Path(nu).parts:
        return "archives_fournisseurs/" + nu
    raise ValueError(f"Fichier inattendu dans la sauvegarde : {relatif}")


def restaurer(
    dossier_sauvegarde: Path | str,
    racine_cible: Path | str,
    *,
    ecraser: bool = False,
) -> dict[str, object]:
    """Restaure une sauvegarde chiffree dans une arborescence d'application.

    Tous les fichiers sont d'abord dechiffres et verifies dans un dossier
    temporaire. Si un fichier cible existe deja, rien n'est ecrit sauf avec
    ``ecraser=True``. La base restauree est ouverte par SQLite avant installation.

    Returns:
        ``{"fichiers": n, "base": chemin, "verifie": True}``.
    """
    source = Path(dossier_sauvegarde)
    cible = Path(racine_cible)
    valide, raison = verifier_manifeste(source)
    if not valide:
        raise ValueError(f"Sauvegarde invalide : {raison}")
    try:
        manifeste = json.loads((source / "MANIFESTE.json").read_text(encoding="utf-8"))
        fichiers = manifeste["fichiers"]
    except (OSError, ValueError, KeyError, TypeError) as exc:
        raise ValueError(f"Manifeste illisible : {exc}") from exc
    if not isinstance(fichiers, list) or not fichiers:
        raise ValueError("La sauvegarde ne contient aucun fichier.")

    cible.mkdir(parents=True, exist_ok=True, mode=0o700)
    permissions.proteger_chemin(cible, 0o700)
    temporaire = Path(tempfile.mkdtemp(prefix=".restauration-", dir=cible))
    permissions.proteger_chemin(temporaire, 0o700)
    installations: list[tuple[Path, Path]] = []
    try:
        for entree in fichiers:
            relatif = str(entree.get("chemin") or "") if isinstance(entree, dict) else ""
            destination_relative = _cible_restauration(relatif)
            if destination_relative is None:
                continue
            fichier_source = source / relatif
            fichier_temporaire = temporaire / destination_relative
            if coffre.est_chiffre(fichier_source):
                coffre.dechiffrer_vers(fichier_source, fichier_temporaire)
            else:
                ecriture_atomique.copier_fichier(fichier_source, fichier_temporaire)
            installations.append((fichier_temporaire, cible / destination_relative))

        base = temporaire / "data" / "factures.db"
        if not base.is_file() or not _integrite_sqlite(base):
            raise ValueError("La base restaurée est absente ou illisible.")
        conflits = [str(destination) for _, destination in installations if destination.exists()]
        if conflits and not ecraser:
            raise FileExistsError(
                "La restauration a été arrêtée : des fichiers existent déjà. "
                "Utilisez --ecraser après avoir sauvegardé l'état actuel."
            )
        for fichier_temporaire, destination in installations:
            destination.parent.mkdir(parents=True, exist_ok=True)
            os.replace(fichier_temporaire, destination)
        permissions.proteger_arbre(cible / "data")
        permissions.proteger_arbre(cible / "pour_mon_comptable")
        permissions.proteger_arbre(cible / "config")
        permissions.proteger_arbre(cible / "archives_fournisseurs")
        permissions.proteger_arbre(cible / PREFIXE_A_VERIFIER)
        logger.info(
            "RESTAURATION : %s fichier(s) vérifié(s) vers %s.",
            len(installations),
            cible,
        )
    finally:
        shutil.rmtree(temporaire, ignore_errors=True)

    return {
        "fichiers": len(installations),
        "base": str(cible / "data" / "factures.db"),
        "verifie": True,
    }


# ---------------------------------------------------------------------------
# Creation
# ---------------------------------------------------------------------------
def copier_base_sqlite(source: Path | str, destination: Path | str) -> bool:
    """Copie une base ouverte par l'API SQLite, sans fichier a moitie ecrit."""
    source = Path(source)
    destination = Path(destination)
    if not source.is_file():
        logger.warning("Base absente, sauvegarde refusee : %s", source)
        return False
    try:
        destination.parent.mkdir(parents=True, exist_ok=True)
        origine = sqlite3.connect(f"file:{source}?mode=ro", uri=True)
        but = sqlite3.connect(destination)
        try:
            with but:
                origine.backup(but)
        finally:
            but.close()
            origine.close()
        return True
    except (OSError, sqlite3.Error) as exc:
        logger.error("Copie SQLite impossible : %s", exc)
        return False


def _copier(source: Path, destination: Path) -> bool:
    """Chiffre un fichier source dans la sauvegarde."""
    if not source.is_file():
        return False
    try:
        coffre.chiffrer(source, destination / f"{source.name}{SUFFIXE_CHIFFRE}")
        return True
    except (OSError, coffre.ErreurChiffrement) as exc:
        logger.warning("Sauvegarde impossible pour %s : %s", source.name, exc)
        return False


def _copier_arbre(source: Path, destination: Path) -> int:
    """Copie les fichiers d'un dossier en gardant ses sous-dossiers."""
    if not source.is_dir():
        return 0
    copies = 0
    for fichier in sorted(source.rglob("*")):
        if not fichier.is_file():
            continue
        relatif = fichier.relative_to(source)
        dossier_cible = destination / relatif.parent
        try:
            dossier_cible.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            logger.warning("Sauvegarde impossible pour %s : %s", fichier, exc)
            continue
        if _copier(fichier, dossier_cible):
            copies += 1
    return copies


def _precedents_pdf(
    racine: Path,
) -> dict[str, tuple[Path, dict[str, Any]]]:
    """Entrees PDF de la derniere sauvegarde lisible avec la meme cle."""
    try:
        empreinte_actuelle = coffre.empreinte_cle()
    except coffre.ErreurChiffrement:
        return {}
    for _jour, dossier in reversed(_sauvegardes(racine)):
        try:
            donnees = json.loads(
                (dossier / "MANIFESTE.json").read_text(encoding="utf-8")
            )
            chiffrement = donnees.get("chiffrement")
            fichiers = donnees.get("fichiers")
            if not isinstance(chiffrement, dict) or not isinstance(fichiers, list):
                continue
            if str(chiffrement.get("cle_sha256") or "") != empreinte_actuelle:
                continue
            entrees = {
                str(entree["chemin"]): (dossier, entree)
                for entree in fichiers
                if isinstance(entree, dict) and entree.get("source_sha256")
            }
            if entrees:
                return entrees
        except (OSError, ValueError, TypeError, KeyError):
            continue
    return {}


def _copier_pdf_incremental(
    source: Path,
    relative: Path,
    destination: Path,
    precedents: dict[str, tuple[Path, dict[str, Any]]],
    prefixe: str = PREFIXE_ARCHIVES,
) -> tuple[str | None, str]:
    """Copie un PDF actif, ou reutilise son chiffre inchange.

    Un PDF dont l'empreinte n'a pas change est lie au fichier chiffre de la
    sauvegarde precedente. Une copie simple sert de repli si le lien physique
    n'est pas possible (autre disque, systeme de fichiers).

    Returns:
        (chemin relatif dans la sauvegarde ou None, empreinte SHA-256 du PDF)
    """
    relatif = (
        Path(prefixe) / f"{relative.as_posix()}{SUFFIXE_CHIFFRE}"
    ).as_posix()
    cible = destination / relatif
    source_sha = empreinte(source)
    try:
        cible.parent.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        logger.warning("PDF de sauvegarde non prepare %s : %s", source, exc)
        return None, source_sha

    precedent = precedents.get(relatif)
    if precedent is not None:
        dossier_precedent, entree = precedent
        ancien = dossier_precedent / relatif
        if (
            str(entree.get("source_sha256") or "") == source_sha
            and ancien.is_file()
        ):
            try:
                if empreinte(ancien) == str(entree.get("sha256") or ""):
                    try:
                        os.link(ancien, cible)
                    except OSError:
                        shutil.copy2(ancien, cible)
                    os.chmod(cible, 0o600)
                    return relatif, source_sha
            except OSError as exc:
                logger.warning("PDF de sauvegarde non reutilise %s : %s", source, exc)

    if _copier(source, cible.parent):
        return relatif, source_sha
    return None, source_sha


def _copier_pdfs_sauvegarde(
    source: Path,
    prefixe: str,
    destination: Path,
    precedents: dict[str, tuple[Path, dict[str, Any]]],
    pdf_sources: dict[str, str],
) -> int:
    """Copie les PDF actifs d'un dossier et renvoie le nombre copie."""
    copies = 0
    for fichier in _fichiers_pdf(source):
        try:
            relatif = fichier.relative_to(source)
            chemin_sauvegarde, source_sha = _copier_pdf_incremental(
                fichier, relatif, destination, precedents, prefixe
            )
        except (OSError, ValueError) as exc:
            logger.warning("PDF de sauvegarde ignore %s : %s", fichier, exc)
            continue
        if chemin_sauvegarde is None:
            continue
        copies += 1
        pdf_sources[chemin_sauvegarde] = source_sha
    return copies


def _supprimer(chemin: Path) -> None:
    """Supprime un fichier ou un dossier, sans echouer sur un reste partiel."""
    if chemin.is_dir() and not chemin.is_symlink():
        shutil.rmtree(chemin)
    else:
        chemin.unlink(missing_ok=True)


def _nettoyer_copies_externes(dossier: Path) -> None:
    """Ne garde que les dernieres copies du sous-dossier dedie."""
    trouvees = [
        (jour, chemin)
        for jour, chemin in _sauvegardes(dossier)
        if (chemin / "MANIFESTE.json").is_file()
    ]
    for _jour, chemin in trouvees[:-A_GARDER]:
        try:
            shutil.rmtree(chemin)
            logger.info("Ancienne copie externe supprimee : %s", chemin.name)
        except OSError as exc:
            logger.warning("Ancienne copie externe non supprimee : %s", exc)


def _nettoyer_instantanes(racine: Path) -> None:
    """Supprime les instantanes de copie restes d'une execution interrompue."""
    maintenant = time.time()
    try:
        restes = list(racine.glob(".copie-*"))
    except OSError:
        return
    for chemin in restes:
        if not chemin.is_dir() or chemin.is_symlink():
            continue
        try:
            if maintenant - chemin.stat().st_mtime <= 86400:
                continue
            shutil.rmtree(chemin)
            logger.info("Instantane de copie supprime : %s", chemin.name)
        except OSError as exc:
            logger.warning("Instantane de copie non supprime : %s", exc)


def _nettoyer_anciennes(dossier: Path | str | None = None) -> None:
    """Ne garde que les dernieres sauvegardes, supprime les plus vieilles."""
    trouvees = _sauvegardes(dossier)
    for _jour, dossier_sauvegarde in trouvees[:-A_GARDER] if len(trouvees) > A_GARDER else []:
        try:
            shutil.rmtree(dossier_sauvegarde)
            logger.info("Ancienne sauvegarde supprimee : %s", dossier_sauvegarde.name)
        except OSError as exc:
            logger.warning(
                "Ancienne sauvegarde non supprimee %s : %s", dossier_sauvegarde.name, exc
            )


def _dossiers_travail(chemins: Chemins) -> tuple[tuple[str, Path], ...]:
    """Dossiers de travail que la copie et la cle ne doivent jamais cotoyer."""
    return (
        ("arrivée", chemins.entree),
        ("rangement", chemins.archives),
        ("à vérifier", chemins.a_verifier),
        ("doublons", chemins.doublons),
        ("documents écartés", chemins.ecartes),
        ("comptable", chemins.comptable),
        ("factures annulées", Path(chemins.archives).parent / "factures_annulees"),
    )


def verifier_destination_copie(
    destination: Path | str,
    racine: Path | str | None = None,
    chemins: Chemins | None = None,
) -> Path:
    """Valide le dossier qui recoit une copie des sauvegardes.

    Le dossier doit exister. Il ne doit pas etre dans les sauvegardes, dans
    un dossier de travail ou reserve au logiciel, ni etre le disque ou le
    dossier personnel entier.
    """
    cible = Path(destination).expanduser().resolve()
    if not cible.is_dir():
        raise ValueError(
            "Le dossier de copie n'existe pas. Branchez le disque puis choisissez-le."
        )
    source = Path(racine or SAUVEGARDES_DIR).expanduser().resolve()
    if cible == source or source in cible.parents or cible in source.parents:
        raise ValueError(
            "Le dossier de copie ne doit pas être dans le dossier des sauvegardes."
        )
    if chemins is not None:
        for libelle, dossier in _dossiers_travail(chemins):
            dossier_resolu = Path(dossier).expanduser().resolve()
            if cible == dossier_resolu or dossier_resolu in cible.parents:
                raise ValueError(
                    "Le dossier de copie ne doit pas être un dossier de travail "
                    f"du logiciel (« {libelle} »)."
                )
    for protege in (CONFIG_DIR, DATA_DIR, LOG_DIR):
        protege_resolu = Path(protege).expanduser().resolve()
        if cible == protege_resolu or protege_resolu in cible.parents:
            raise ValueError(
                "Le dossier de copie ne doit pas être dans un dossier réservé au logiciel."
            )
    racine_resolue = RACINE.expanduser().resolve()
    if cible == racine_resolue or racine_resolue in cible.parents:
        raise ValueError(
            "Le dossier de copie ne doit pas être dans le dossier du logiciel."
        )
    if cible == Path(cible.anchor) or cible == Path.home().resolve():
        raise ValueError(
            "Choisissez un dossier dédié, pas le disque entier ni votre dossier personnel."
        )
    return cible


def verifier_destination_cle(
    destination: Path | str, chemins: Chemins | None = None
) -> Path:
    """Valide le dossier qui recoit une copie de la cle de dechiffrement.

    La cle ne doit jamais etre rangee avec les sauvegardes, dans un dossier de
    travail, dans la configuration ou dans les copies de sauvegarde.
    """
    cible = Path(destination).expanduser().resolve()
    if not cible.is_dir():
        raise ValueError(
            "Le dossier choisi n'existe pas. Branchez le disque puis choisissez-le."
        )
    for dossier, libelle in (
        (CONFIG_DIR, "le dossier de configuration du logiciel"),
        (SAUVEGARDES_DIR, "le dossier des sauvegardes"),
        (DATA_DIR, "le dossier des données du logiciel"),
        (LOG_DIR, "le dossier des journaux du logiciel"),
    ):
        dossier_resolu = Path(dossier).expanduser().resolve()
        if cible == dossier_resolu or dossier_resolu in cible.parents:
            raise ValueError(f"Le dossier de la clé ne doit pas être {libelle}.")
    racine_resolue = RACINE.expanduser().resolve()
    if cible == racine_resolue or racine_resolue in cible.parents:
        raise ValueError(
            "Le dossier de la clé ne doit pas être dans le dossier du logiciel."
        )
    if cible == Path(cible.anchor) or cible == Path.home().resolve():
        raise ValueError(
            "Choisissez un dossier dédié, pas le disque entier ni votre dossier personnel."
        )
    if chemins is not None:
        for libelle, dossier in _dossiers_travail(chemins):
            dossier_resolu = Path(dossier).expanduser().resolve()
            if cible == dossier_resolu or dossier_resolu in cible.parents:
                raise ValueError(
                    "Le dossier de la clé ne doit pas être un dossier de travail "
                    f"du logiciel (« {libelle} »)."
                )
        copie = chemins.copie_sauvegardes
        if copie is not None:
            copie_resolue = Path(copie).expanduser().resolve()
            if (
                cible == copie_resolue
                or copie_resolue in cible.parents
                or cible in copie_resolue.parents
            ):
                raise ValueError(
                    "Le dossier de la clé doit être séparé du dossier des copies "
                    "de sauvegarde."
                )
    return cible


def copier_externe(
    dossier: Path,
    destination: Path | str,
    racine: Path | str | None = None,
    chemins: Chemins | None = None,
    nom: str | None = None,
) -> tuple[Path | None, str]:
    """Copie une sauvegarde installee vers le dossier choisi.

    Les copies sont rangees dans un sous-dossier dedie : le reste du dossier
    choisi n'est jamais touche. La copie est verifiee avec le manifeste. Un
    echec ne remet pas en cause la sauvegarde locale. `nom` est le nom de la
    copie datee quand la source est un instantane au nom temporaire.

    Returns:
        (chemin de la copie ou None, message d'echec ou "")
    """
    try:
        dest = verifier_destination_copie(destination, racine, chemins)
    except ValueError as exc:
        message = str(exc)
        logger.warning("Copie externe refusee : %s", exc)
        return None, message

    nom_cible = nom or dossier.name
    depot = dest / SOUS_DOSSIER_COPIE
    cible = depot / nom_cible
    temporaire = depot / f".{nom_cible}.en-cours"
    ancienne = depot / f".{nom_cible}.ancienne"
    try:
        depot.mkdir(parents=True, exist_ok=True)
        # Un dossier du meme nom qui n'est pas une sauvegarde ne doit jamais
        # etre remplace : c'est peut-etre un dossier personnel de l'utilisateur.
        if cible.exists() and not (cible / "MANIFESTE.json").is_file():
            raise OSError(
                "un dossier de même date existe déjà dans "
                f"« {depot.name} » et n'est pas une sauvegarde"
            )
        if temporaire.exists():
            shutil.rmtree(temporaire)
        # copyfile evite les erreurs de droits sur un disque externe (exFAT).
        shutil.copytree(dossier, temporaire, copy_function=shutil.copyfile)
        valide, raison = verifier_manifeste(temporaire)
        if not valide:
            raise OSError(f"la copie ne correspond pas au manifeste ({raison})")
        if (temporaire / "config" / "cle_sauvegarde.bin").exists():
            raise OSError("la clé de sauvegarde ne doit pas être copiée")
        if ancienne.exists():
            _supprimer(ancienne)
        if cible.exists():
            cible.rename(ancienne)
        try:
            temporaire.rename(cible)
        except OSError:
            if ancienne.exists() and not cible.exists():
                ancienne.rename(cible)
            raise
    except (OSError, ValueError) as exc:
        shutil.rmtree(temporaire, ignore_errors=True)
        message = f"La copie externe n'a pas pu être créée : {exc}"
        logger.warning("Copie externe impossible : %s", exc)
        return None, message

    if ancienne.exists():
        try:
            _supprimer(ancienne)
        except OSError as exc:
            logger.warning("Ancienne copie externe non supprimee : %s", exc)
    _nettoyer_copies_externes(depot)
    try:
        permissions.proteger_arbre(cible)
    except OSError as exc:
        logger.debug("Permissions de la copie externe non modifiables : %s", exc)
    logger.info("Copie externe creee : %s", cible)
    return cible, ""


def preparer_copie(
    dossier: Path | None, chemins: Chemins
) -> tuple[Path | None, str]:
    """Prepare un instantane immuable de la sauvegarde, sous le verrou.

    Les fichiers sont relies par des liens physiques : l'instantane ne prend
    presque pas de place et ne change pas si une nouvelle sauvegarde du jour
    remplace le dossier d'origine. La copie lente se fait ensuite hors du
    verrou des operations, sur cet instantane.

    Returns:
        (dossier de l'instantane ou None, message d'echec ou "")
    """
    if dossier is None or not chemins.copie_sauvegardes:
        return None, ""
    source: Path | None = None
    try:
        source = Path(
            tempfile.mkdtemp(prefix=f".copie-{dossier.name}-", dir=dossier.parent)
        )
        shutil.copytree(dossier, source, dirs_exist_ok=True, copy_function=os.link)
    except OSError as exc:
        if source is not None:
            shutil.rmtree(source, ignore_errors=True)
        logger.warning("Instantane de copie impossible : %s", exc)
        return None, f"La copie externe n'a pas pu être préparée : {exc}"
    return source, ""


def oublier_source_copie(source: Path | None) -> None:
    """Supprime l'instantane apres la copie."""
    if source is not None and source.name.startswith(".copie-"):
        shutil.rmtree(source, ignore_errors=True)


def copier_si_configure(
    source: Path | None,
    chemins: Chemins,
    nom_copie: str = "",
    racine: Path | str | None = None,
) -> str:
    """Copie un instantane, hors du verrou des operations.

    Le verrou « copie » attend son tour. Cette copie est faite par la file de
    fond : un disque lent ne bloque ni un tri ni une sauvegarde.

    Returns:
        Le message d'echec, ou "" si la copie a reussi ou n'est pas configuree.
    """
    if source is None or not chemins.copie_sauvegardes:
        return ""
    verrou = Verrou("copie")
    try:
        verrou.acquerir(attente=float("inf"))
    except OSError as exc:
        return f"La copie externe n'a pas pu être créée : {exc}"
    try:
        _chemin, echec = copier_externe(
            source,
            chemins.copie_sauvegardes,
            racine=racine,
            chemins=chemins,
            nom=nom_copie or None,
        )
        return echec
    finally:
        verrou.relacher()


def _notifier_resultat_copie(resultat: dict[str, Any]) -> None:
    """Transmet le resultat au proprietaire de la file, s'il y en a un."""
    notificateur = _notificateur_copie
    if notificateur is None:
        return
    try:
        notificateur(resultat)
    except Exception:
        logger.exception("Notification de la copie impossible")


def _publier_resultat_copie(resultat: dict[str, Any]) -> None:
    """Garde le resultat pour la ligne de commande, puis previent l'interface."""
    with _verrou_resultats_copies:
        _resultats_copies.append(resultat)
    _notifier_resultat_copie(resultat)


def _nom_copie_lisible(nom: str) -> str:
    """Date ISO du dossier de sauvegarde, ecrite a la francaise."""
    try:
        jour = date.fromisoformat(nom[:10])
    except ValueError:
        return nom
    return f"{jour.strftime('%d/%m/%Y')}{nom[10:]}"


def _boucle_copies() -> None:
    """Copie les instantanes un par un, hors du fil de l'interface."""
    while True:
        demande = _file_copies.get()
        try:
            echec = copier_si_configure(
                demande.source,
                demande.chemins,
                nom_copie=demande.nom,
                racine=demande.racine,
            )
            resultat: dict[str, Any] = {
                "ok": not echec,
                "message": echec
                or "Copie externe terminée : sauvegarde du "
                f"{_nom_copie_lisible(demande.nom)}.",
                "nom": demande.nom,
                "destination": str(demande.chemins.copie_sauvegardes or ""),
            }
            _publier_resultat_copie(resultat)
        except Exception:
            logger.exception("Copie externe en arriere-plan impossible")
            _publier_resultat_copie(
                {
                    "ok": False,
                    "message": "La copie externe n'a pas pu être créée.",
                    "nom": demande.nom,
                    "destination": str(demande.chemins.copie_sauvegardes or ""),
                }
            )
        finally:
            oublier_source_copie(demande.source)
            _file_copies.task_done()


def _demarrer_file_copies() -> None:
    """Demarre le fil de fond une seule fois."""
    global _fil_copies
    if _fil_copies is not None and _fil_copies.is_alive():
        return
    with _verrou_file_copies:
        if _fil_copies is None or not _fil_copies.is_alive():
            _fil_copies = threading.Thread(
                target=_boucle_copies,
                name="copies-sauvegardes",
                daemon=True,
            )
            _fil_copies.start()


def definir_notificateur_copie(
    notificateur: Callable[[dict[str, Any]], None] | None,
) -> None:
    """Enregistre la fonction qui recoit le resultat des copies de fond."""
    global _notificateur_copie
    _notificateur_copie = notificateur


def demander_copie(
    source: Path | None,
    chemins: Chemins,
    nom_copie: str = "",
    racine: Path | str | None = None,
) -> bool:
    """Met une copie en attente et rend la main tout de suite.

    L'instantane `source` a ete prepare sous le verrou des operations. Le fil
    de fond fait la copie et previent l'interface quand elle finit.
    """
    if source is None or not chemins.copie_sauvegardes:
        oublier_source_copie(source)
        return False
    _demarrer_file_copies()
    _file_copies.put(
        DemandeCopie(
            source=source,
            chemins=chemins,
            nom=nom_copie or source.name,
            racine=Path(racine) if racine else None,
        )
    )
    return True


def attendre_copies() -> list[dict[str, Any]]:
    """Attend la fin des copies en attente et rend leurs resultats."""
    _file_copies.join()
    with _verrou_resultats_copies:
        resultats = list(_resultats_copies)
        _resultats_copies.clear()
    return resultats


def exporter_cle(
    destination: Path | str, chemins: Chemins | None = None
) -> Path:
    """Enregistre une copie de la cle de dechiffrement dans un autre dossier."""
    dest = verifier_destination_cle(destination, chemins)
    cible = dest / f"cle_sauvegarde-{date.today().isoformat()}.bin"
    coffre.exporter_cle(cible)
    logger.info("Copie de la cle de sauvegarde creee : %s", cible)
    return cible


def creer(
    chemins: Chemins, dossier_sauvegardes: Path | str | None = None
) -> tuple[Path | None, int]:
    """Cree une sauvegarde datee du jour.

    Returns:
        (dossier cree ou None en cas d'echec, nombre de fichiers copies)

    En cas d'echec, `dernier_echec` contient un message visible pour
    l'interface. Un echec d'installation ne supprime jamais l'archive du jour
    deja presente : elle est remise en place avant de retourner None.

    La copie externe n'est pas faite ici : `preparer_copie` prepare un
    instantane sous le verrou, puis la file de fond le copie sans bloquer
    l'interface ni le tri.
    """
    global dernier_echec
    dernier_echec = ""
    racine = Path(dossier_sauvegardes) if dossier_sauvegardes else SAUVEGARDES_DIR
    try:
        verifier_chemins_travail(chemins, racine)
    except ValueError as exc:
        logger.error("Sauvegarde refusee : %s", exc)
        dernier_echec = f"La sauvegarde a été refusée : {exc}"
        return None, 0

    jour = date.today()
    cible = racine / jour.isoformat()
    temporaire = racine / ".en-cours"
    precedents_pdf = _precedents_pdf(racine)

    try:
        racine.mkdir(parents=True, exist_ok=True)
        if temporaire.exists():
            shutil.rmtree(temporaire)
        temporaire.mkdir(parents=True, mode=0o700)
        permissions.proteger_chemin(temporaire, 0o700)
    except OSError as exc:
        logger.error("Sauvegarde impossible (dossier non creable) : %s", exc)
        dernier_echec = (
            "La sauvegarde n'a pas pu être créée : le dossier de sauvegarde "
            "n'est pas accessible."
        )
        return None, 0

    copies = 0
    pdf_sources: dict[str, str] = {}
    base_temporaire = temporaire / "factures.db"
    if copier_base_sqlite(Path(chemins.base_db), base_temporaire):
        permissions.proteger_chemin(base_temporaire, 0o600)
        try:
            coffre.chiffrer(
                base_temporaire,
                temporaire / f"factures.db{SUFFIXE_CHIFFRE}",
            )
            base_temporaire.unlink(missing_ok=True)
            copies += 1
        except (OSError, coffre.ErreurChiffrement) as exc:
            logger.error("Chiffrement de la base impossible : %s", exc)
            shutil.rmtree(temporaire, ignore_errors=True)
            dernier_echec = (
                "La sauvegarde n'a pas pu être chiffrée. Vérifiez la clé de "
                "sauvegarde dans config/cle_sauvegarde.bin."
            )
            return None, 0
    else:
        shutil.rmtree(temporaire, ignore_errors=True)
        dernier_echec = (
            "La sauvegarde n'a pas pu être créée : la copie de la base a échoué."
        )
        return None, 0
    for fichier in (chemins.suivi_xlsx, chemins.tva_xlsx):
        if _copier(Path(fichier), temporaire):
            copies += 1
    for nom in FICHIERS_COMPTABLES:
        if _copier(Path(chemins.comptable) / nom, temporaire):
            copies += 1

    dossier_config = temporaire / "config"
    try:
        dossier_config.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        logger.warning("Dossier config de sauvegarde non créé : %s", exc)
    for nom in ("fournisseurs.json", "dernier_tri_auto.json"):
        if _copier(CONFIG_DIR / nom, dossier_config):
            copies += 1
    copies += _copier_arbre(
        Path(chemins.archives).parent / "factures_annulees",
        temporaire / "factures_annulees",
    )

    copies += _copier_pdfs_sauvegarde(
        Path(chemins.archives),
        PREFIXE_ARCHIVES,
        temporaire,
        precedents_pdf,
        pdf_sources,
    )
    copies += _copier_pdfs_sauvegarde(
        Path(chemins.a_verifier),
        PREFIXE_A_VERIFIER,
        temporaire,
        precedents_pdf,
        pdf_sources,
    )

    try:
        ecriture_atomique.ecrire_texte(
            temporaire / "LISEZ-MOI.txt", LISEZ_MOI.format(jour=jour.strftime("%d/%m/%Y"))
        )
        copies += 1
    except OSError as exc:
        logger.warning("Notice de sauvegarde non ecrite : %s", exc)

    attendus = _fichiers_attendus(chemins)
    if copies != attendus:
        logger.error("Sauvegarde incomplete : %d fichier(s) sur %d attendus", copies, attendus)
        shutil.rmtree(temporaire, ignore_errors=True)
        dernier_echec = (
            f"La sauvegarde est incomplète ({copies} fichier(s) copié(s) sur "
            f"{attendus}). L'ancienne sauvegarde est conservée."
        )
        return None, 0

    try:
        ecrire_manifeste(temporaire, chiffrement=True, sources=pdf_sources)
        valide, raison = verifier_manifeste(temporaire)
        if not valide:
            logger.error("Sauvegarde incomplete, elle n'est pas installee : %s", raison)
            shutil.rmtree(temporaire, ignore_errors=True)
            dernier_echec = (
                "La sauvegarde n'a pas été installée : sa vérification a échoué. "
                "L'ancienne sauvegarde est conservée."
            )
            return None, 0

        # On met l'ancienne sauvegarde du jour de cote, puis on installe la
        # nouvelle. Si le renommage echoue, l'ancienne est remise en place :
        # aucune sauvegarde valide n'est perdue.
        ancienne: Path | None = None
        if cible.exists():
            ancienne = racine / f".ancienne-{cible.name}"
            if ancienne.exists():
                _supprimer(ancienne)
            cible.rename(ancienne)
        try:
            temporaire.rename(cible)
        except OSError:
            if ancienne is not None and ancienne.exists() and not cible.exists():
                ancienne.rename(cible)
            raise
        if ancienne is not None:
            try:
                _supprimer(ancienne)
            except OSError as exc:
                logger.warning("Ancienne sauvegarde non supprimée (%s) : %s", ancienne, exc)
    except OSError as exc:
        logger.error("Sauvegarde impossible (renommage) : %s", exc)
        shutil.rmtree(temporaire, ignore_errors=True)
        dernier_echec = (
            "La nouvelle sauvegarde n'a pas pu être installée. "
            "L'ancienne sauvegarde du jour est conservée."
        )
        return None, 0

    # Les fichiers viennent d'etre chiffres ; on renforce aussi les droits du
    # dossier. Sur Windows, le chiffrement reste la protection principale.
    permissions.proteger_arbre(cible)
    permissions.proteger_chemin(racine, 0o700)
    _nettoyer_anciennes(racine)
    _nettoyer_instantanes(racine)
    logger.info("SAUVEGARDE CHIFFREE : %s (%d fichiers)", cible.name, copies)
    return cible, copies


def si_besoin(
    chemins: Chemins, dossier_sauvegardes: Path | str | None = None
) -> Path | None:
    """Cree une sauvegarde si la derniere date de plus de sept jours.

    Returns:
        Le dossier cree, ou None si une sauvegarde recente existe deja.
        En cas d'echec, `dernier_echec` contient le message a afficher.
    """
    global dernier_echec
    dernier_echec = ""
    jour, _ = derniere(dossier_sauvegardes)
    if jour is not None and (date.today() - jour).days < INTERVALLE_JOURS:
        return None

    dossier, copies = creer(chemins, dossier_sauvegardes)
    if dossier is None:
        dernier_echec = (
            "La sauvegarde automatique n'a pas pu être créée. "
            "Vérifiez l'espace libre et les droits du dossier sauvegardes."
        )
        return None
    logger.info("Sauvegarde hebdomadaire a jour (%d fichiers).", copies)
    return dossier


# ---------------------------------------------------------------------------
# Etat pour l'interface
# ---------------------------------------------------------------------------
def etat(dossier: Path | str | None = None) -> dict[str, object]:
    """Phrases affichees sous le bouton « Sauvegarder maintenant »."""
    jour, fichiers = derniere(dossier)
    if jour is None:
        return {
            "sauvegarde_date": "",
            "sauvegarde_fichiers": 0,
            "sauvegarde_texte": (
                "Aucune sauvegarde pour le moment : elle se fera toute seule, "
                "sans action de votre part."
            ),
            "sauvegarde_prochaine": "",
        }

    quand = jour.strftime("%d/%m/%Y")
    prochaine = jour + timedelta(days=INTERVALLE_JOURS)
    derniere_copie = _sauvegardes(dossier)[-1][1]
    protegee = (derniere_copie / f"factures.db{SUFFIXE_CHIFFRE}").is_file()
    texte = (
        f"Dernière sauvegarde : {quand} ({fichiers} fichier"
        f"{'s' if fichiers > 1 else ''})"
        + (", chiffrée AES-256." if protegee else ".")
        + " Une copie se fait automatiquement chaque semaine, sans attendre "
        "une ouverture ou un tri."
    )
    return {
        "sauvegarde_date": quand,
        "sauvegarde_fichiers": fichiers,
        "sauvegarde_chiffree": protegee,
        "sauvegarde_texte": texte,
        "sauvegarde_prochaine": f"Prochaine sauvegarde : {prochaine.strftime('%d/%m/%Y')}.",
    }
