"""Remise a zero de l'application, precedee d'une sauvegarde complete.

Utilise quand le gerant veut « repartir de zero » : la base des factures, les
deux tableaux Excel, les dossiers de travail (factures, archives, doublons,
documents ecartes, factures annulees, dossier comptable) et la memoire des
e-mails deja examines sont vides.

Avant de toucher au moindre fichier, tout est copie dans
`sauvegardes/AVANT_RESET_<date>_<heure>/` : les reglages, les fournisseurs, la
base (par l'API SQLite), les tableaux, les factures PDF, les journaux et la
memoire du dernier tri. La copie est verifiee par son manifeste avant que la
base soit videe. Si elle est incomplete, rien n'est efface.
"""

from __future__ import annotations

import logging
import shutil
import sqlite3
from datetime import datetime
from pathlib import Path

from src import excel_manager, export_comptable, permissions, sauvegarde
from src.config import CONFIG_DIR, DATA_DIR, SAUVEGARDES_DIR, Chemins
from src.database import BaseFactures
from src.securite_chemins import verifier_chemins_travail, verifier_dossier_vidage

logger = logging.getLogger(__name__)


def _compter_fichiers(dossier: Path) -> int:
    try:
        return sum(1 for element in dossier.rglob("*") if element.is_file())
    except OSError:
        return 0


def _copier_dossier(
    source: Path, destination: Path, ignorer: tuple[str, ...] = ()
) -> None:
    if not source.is_dir():
        return
    try:
        shutil.copytree(
            source,
            destination,
            dirs_exist_ok=True,
            ignore=shutil.ignore_patterns(*ignorer) if ignorer else None,
        )
    except OSError as exc:
        logger.warning("Copie de %s impossible : %s", source, exc)


def _copier_fichier(source: Path, destination: Path) -> None:
    if not source.is_file():
        return
    destination.parent.mkdir(parents=True, exist_ok=True)
    try:
        shutil.copy2(source, destination)
    except OSError as exc:
        logger.warning("Copie de %s impossible : %s", source, exc)


def _vider(chemin: Path) -> list[str]:
    """Efface le contenu d'un dossier sans supprimer le dossier lui-meme."""
    verifier_dossier_vidage(chemin)
    if not chemin.is_dir():
        return []
    echecs: list[str] = []
    for element in chemin.iterdir():
        try:
            if element.is_dir() and not element.is_symlink():
                shutil.rmtree(element)
            else:
                element.unlink()
        except OSError as exc:
            logger.warning("Element non supprime (%s) : %s", element, exc)
            echecs.append(
                f"Un élément de « {chemin.name} » n'a pas pu être supprimé ({element.name})."
            )
    return echecs


_FICHIERS_BASE_EXCLUS = (
    "factures.db",
    "factures.db-journal",
    "factures.db-wal",
    "factures.db-shm",
)


def _compter_fichiers_source(dossier: Path, exclusions: tuple[str, ...] = ()) -> int:
    if not dossier.is_dir():
        return 0
    try:
        return sum(
            1
            for element in dossier.rglob("*")
            if element.is_file() and element.name not in exclusions
        )
    except OSError:
        return 0


def _fichiers_attendus(chemins: Chemins) -> int:
    """Nombre de fichiers que la sauvegarde complete doit contenir."""
    total = 0
    # app_settings.json contient les secrets : il n'est jamais recopie dans
    # cette sauvegarde locale non chiffree.
    for fichier in (
        CONFIG_DIR / "fournisseurs.json",
        CONFIG_DIR / "dernier_tri_auto.json",
    ):
        if fichier.is_file():
            total += 1
    total += _compter_fichiers_source(
        DATA_DIR, _FICHIERS_BASE_EXCLUS + ("outlook_token.json",)
    )
    for dossier in (
        Path(chemins.entree),
        Path(chemins.archives),
        Path(chemins.a_verifier),
        Path(chemins.doublons),
        Path(chemins.ecartes),
        Path(chemins.comptable),
        Path(chemins.archives).parent / "factures_annulees",
    ):
        total += _compter_fichiers_source(dossier)
    for fichier in (Path(chemins.suivi_xlsx), Path(chemins.tva_xlsx)):
        if fichier.is_file():
            total += 1
    if Path(chemins.base_db).is_file():
        total += 1
    return total


def sauvegarder(
    chemins: Chemins, dossier_sauvegardes: Path | str | None = None
) -> tuple[Path, int]:
    """Copie tout ce qui va etre efface, puis verifie la copie.

    Raises:
        ValueError: chemin de travail dangereux.
        RuntimeError: base absente ou sauvegarde incomplete.
    """
    racine = Path(dossier_sauvegardes) if dossier_sauvegardes else SAUVEGARDES_DIR
    verifier_chemins_travail(chemins, racine)

    horodatage = datetime.now().strftime("%Y-%m-%d_%H%M")
    cible = racine / f"AVANT_RESET_{horodatage}"
    suffixe = 2
    while cible.exists():
        cible = racine / f"AVANT_RESET_{horodatage}_{suffixe}"
        suffixe += 1

    _copier_fichier(CONFIG_DIR / "fournisseurs.json", cible / "config" / "fournisseurs.json")
    _copier_fichier(
        CONFIG_DIR / "dernier_tri_auto.json",
        cible / "config" / "dernier_tri_auto.json",
    )
    if DATA_DIR.is_dir():
        # La base est copiee separement par l'API SQLite : on evite une copie
        # brute qui pourrait etre prise au milieu d'une ecriture.
        _copier_dossier(
            DATA_DIR,
            cible / "data",
            ignorer=_FICHIERS_BASE_EXCLUS + ("outlook_token.json",),
        )
    for dossier, nom in (
        (Path(chemins.entree), "entree_factures"),
        (Path(chemins.archives), "archives_fournisseurs"),
        (Path(chemins.a_verifier), "A_VERIFIER"),
        (Path(chemins.doublons), "doublons_ignores"),
        (Path(chemins.ecartes), "documents_ecartes"),
        (Path(chemins.comptable), "pour_mon_comptable"),
        (Path(chemins.archives).parent / "factures_annulees", "factures_annulees"),
    ):
        _copier_dossier(dossier, cible / nom)

    for fichier in (Path(chemins.suivi_xlsx), Path(chemins.tva_xlsx)):
        _copier_fichier(fichier, cible / "tableaux" / fichier.name)
    if not sauvegarde.copier_base_sqlite(
        Path(chemins.base_db), cible / "base" / Path(chemins.base_db).name
    ):
        raise RuntimeError("La base des factures n'a pas pu être copiée. Remise à zéro annulée.")

    sauvegarde.ecrire_manifeste(cible)
    valide, raison = sauvegarde.verifier_manifeste(cible)
    if not valide:
        shutil.rmtree(cible, ignore_errors=True)
        raise RuntimeError(f"La sauvegarde est incomplète : {raison}")

    # Le manifeste prouve que les fichiers copies sont intacts ; il ne prouve
    # pas que tous les fichiers source ont ete copies. On compare donc le
    # nombre de fichiers attendus au contenu de la sauvegarde.
    copies = _compter_fichiers(cible)
    attendus = _fichiers_attendus(chemins) + 1  # + MANIFESTE.json
    if copies != attendus:
        shutil.rmtree(cible, ignore_errors=True)
        raise RuntimeError(
            f"La sauvegarde est incomplète ({copies} fichier(s) copié(s) sur {attendus}). "
            "Remise à zéro annulée."
        )

    permissions.proteger_arbre(cible)
    logger.info("Sauvegarde avant remise a zero : %s (%d fichier(s))", cible.name, copies)
    return cible, copies


def reinitialiser(
    chemins: Chemins | None = None, dossier_sauvegardes: Path | str | None = None
) -> dict[str, object]:
    """Sauvegarde tout, puis remet l'application dans son etat de depart.

    Returns:
        {"dossier": chemin de la sauvegarde, "fichiers": nombre copies,
         "factures_effacees": nombre de factures retirees de la base}
    """
    chemins = chemins or Chemins()
    chemin_base = Path(chemins.base_db)

    dossier_sauvegarde, copies = sauvegarder(chemins, dossier_sauvegardes)

    factures_effacees = 0
    if chemin_base.is_file():
        try:
            with sqlite3.connect(chemin_base, timeout=5.0) as connexion:
                connexion.execute("PRAGMA busy_timeout = 5000")
                factures_effacees = int(
                    connexion.execute("SELECT COUNT(*) FROM factures").fetchone()[0]
                )
                connexion.execute("DELETE FROM factures")
                connexion.execute(
                    "DELETE FROM sqlite_sequence WHERE name = 'factures'"
                )
                if connexion.execute(
                    "SELECT 1 FROM sqlite_master "
                    "WHERE type = 'table' AND name = 'factures_a_valider'"
                ).fetchone():
                    connexion.execute("DELETE FROM factures_a_valider")
                    connexion.execute(
                        "DELETE FROM sqlite_sequence WHERE name = 'factures_a_valider'"
                    )
        except sqlite3.Error as exc:
            raise RuntimeError(
                "La base n'a pas pu être vidée. La sauvegarde est conservée."
            ) from exc

    # Tableaux Excel vides, avec leurs en-tetes et leurs formules.
    base = BaseFactures(chemin_base)
    try:
        excel_manager.synchroniser(base, Path(chemins.suivi_xlsx), Path(chemins.tva_xlsx))
    except Exception:
        logger.exception("Tableaux non reinitialises")

    avertissements: list[str] = []
    for dossier in (
        Path(chemins.entree),
        Path(chemins.archives),
        Path(chemins.a_verifier),
        Path(chemins.doublons),
        Path(chemins.ecartes),
        Path(chemins.comptable),
        Path(chemins.archives).parent / "factures_annulees",
    ):
        avertissements.extend(_vider(dossier))

    # Dossier du comptable recree vide, pret pour le prochain tri (ecritures
    # vides, notice et copies des tableaux).
    try:
        resultat_export = export_comptable.preparer(base, chemins)
        alertes_export = resultat_export.get("avertissements")
        if isinstance(alertes_export, (list, tuple)):
            avertissements.extend(str(alerte) for alerte in alertes_export)
        if not resultat_export.get("ok"):
            avertissements.append(
                "Le dossier du comptable n'a pas pu être recréé vide. Vérifiez-le avant le prochain tri."
            )
    except Exception:
        logger.exception("Dossier comptable non prepare")
        avertissements.append(
            "Le dossier du comptable n'a pas pu être recréé vide. Vérifiez-le avant le prochain tri."
        )

    # Memoire des e-mails deja examines et du dernier tri : les boites sont
    # relues au prochain tri.
    for memoire in (
        CONFIG_DIR / "dernier_tri_auto.json",
        DATA_DIR / "gmail_vus.json",
        DATA_DIR / "outlook_vus.json",
        DATA_DIR / "gmail_mails_ignores.json",
        DATA_DIR / "gmail_mails_ignores_curseurs.json",
        DATA_DIR / "outlook_mails_ignores.json",
    ):
        try:
            memoire.unlink(missing_ok=True)
        except OSError as exc:
            logger.warning("Memoire non effacee (%s) : %s", memoire.name, exc)
            avertissements.append(
                f"La mémoire « {memoire.name} » n'a pas pu être effacée."
            )

    permissions.proteger_fichiers(chemins)
    logger.info(
        "REMISE A ZERO terminee : %d facture(s) effacee(s), sauvegarde %s.",
        factures_effacees,
        dossier_sauvegarde.name,
    )
    return {
        "dossier": str(dossier_sauvegarde),
        "nom_dossier": dossier_sauvegarde.name,
        "fichiers": copies,
        "factures_effacees": factures_effacees,
        "avertissements": avertissements,
    }
