"""Garde-fous avant de vider ou de sauvegarder un dossier.

Les dossiers de travail sont choisis par l'utilisateur. Une erreur de choix ne
doit jamais effacer les reglages, la base, les journaux ou les sauvegardes.
"""

from __future__ import annotations

import tempfile
from pathlib import Path

from src.config import CONFIG_DIR, DATA_DIR, LOG_DIR, RACINE, SAUVEGARDES_DIR, Chemins


class CheminDangereux(ValueError):
    """Chemin refuse : il pourrait effacer des donnees importantes."""


def _resolu(chemin: Path | str) -> Path:
    return Path(chemin).expanduser().resolve()


def est_dans(chemin: Path | str, parent: Path | str) -> bool:
    """Vrai si `chemin` est `parent` ou se trouve sous `parent`."""
    chemin_resolu = _resolu(chemin)
    parent_resolu = _resolu(parent)
    return chemin_resolu == parent_resolu or parent_resolu in chemin_resolu.parents


def _dans_dossier_temporaire(chemin: Path) -> bool:
    """Les bacs a sable de test sont autorises, meme sous le profil Windows."""
    temporaire = _resolu(tempfile.gettempdir())
    return chemin == temporaire or temporaire in chemin.parents


def _verifier_dossier_personnel(dossier: Path, libelle: str) -> None:
    """Refuse les sous-dossiers personnels hors projet et hors dossier temporaire."""
    personnel = _resolu(Path.home())
    racine = _resolu(RACINE)
    if dossier == personnel or dossier in personnel.parents:
        raise CheminDangereux(
            f"{libelle} est votre dossier personnel : choisissez un dossier "
            "dans le projet ou sur un autre disque."
        )
    if personnel in dossier.parents and racine not in dossier.parents:
        if not _dans_dossier_temporaire(dossier):
            raise CheminDangereux(
                f"{libelle} se trouve dans votre dossier personnel. "
                "Choisissez un dossier dans le projet, un dossier temporaire "
                "ou un autre disque."
            )


def verifier_dossier_vidage(chemin: Path | str) -> None:
    """Refuse un dossier que la remise a zero ne doit jamais vider."""
    dossier = _resolu(chemin)
    racine = _resolu(RACINE)

    if dossier == Path(dossier.anchor):
        raise CheminDangereux("Le disque entier ne peut pas etre vide.")
    if dossier == racine or dossier in racine.parents:
        raise CheminDangereux(
            "Ce dossier contient le logiciel : choisissez un dossier separe."
        )
    _verifier_dossier_personnel(dossier, "Ce dossier")

    for protege in (CONFIG_DIR, DATA_DIR, LOG_DIR, SAUVEGARDES_DIR):
        protege_resolu = _resolu(protege)
        if dossier == protege_resolu or protege_resolu in dossier.parents:
            raise CheminDangereux(
                f"Le dossier « {protege_resolu.name} » est reserve au logiciel."
            )


def verifier_dossier_sauvegarde(chemin: Path | str) -> None:
    """Refuse un dossier de sauvegarde melange aux donnees de travail.

    Le dossier `sauvegardes/` et ses sous-dossiers restent autorises. Un
    dossier choisi dans `config/`, `data/` ou `logs/`, dans la racine du
    projet ou dans le dossier personnel est refuse.
    """
    dossier = _resolu(chemin)
    sauvegardes = _resolu(SAUVEGARDES_DIR)
    if dossier == sauvegardes or sauvegardes in dossier.parents:
        return
    if dossier == _resolu(RACINE) or dossier in _resolu(RACINE).parents:
        raise CheminDangereux(
            "Le dossier de sauvegarde ne peut pas etre la racine du projet."
        )
    _verifier_dossier_personnel(dossier, "Le dossier de sauvegarde")
    for protege in (CONFIG_DIR, DATA_DIR, LOG_DIR):
        protege_resolu = _resolu(protege)
        if (
            dossier == protege_resolu
            or protege_resolu in dossier.parents
            or dossier in protege_resolu.parents
        ):
            raise CheminDangereux(
                f"Le dossier de sauvegarde ne doit pas etre dans « {protege_resolu.name} » "
                "ni le contenir."
            )


def verifier_fichier_travail(chemin: Path | str, libelle: str) -> None:
    """Refuse un fichier de travail dans un dossier personnel ou protege."""
    fichier = _resolu(chemin)
    racine = _resolu(RACINE)
    if fichier == racine or fichier in racine.parents:
        raise CheminDangereux(
            f"{libelle} ne peut pas remplacer le dossier du logiciel."
        )
    _verifier_dossier_personnel(fichier, f"Le fichier « {libelle} »")
    for protege in (CONFIG_DIR, LOG_DIR, SAUVEGARDES_DIR):
        protege_resolu = _resolu(protege)
        if fichier == protege_resolu or protege_resolu in fichier.parents:
            raise CheminDangereux(
                f"Le fichier « {libelle} » ne doit pas être dans le dossier "
                f"« {protege_resolu.name} »."
            )
    if fichier.is_dir():
        raise CheminDangereux(f"« {libelle} » est un dossier, pas un fichier.")


def verifier_chemins_travail(
    chemins: Chemins, dossier_sauvegardes: Path | str | None = None
) -> None:
    """Verifie que les six dossiers de travail sont separes et surs.

    Les dossiers d'arrivee, d'archives, A_VERIFIER, doublons, documents ecartes
    et comptable ne doivent pas etre identiques ni contenus l'un dans l'autre.
    """
    dossiers = {
        "arrivee": Path(chemins.entree),
        "archives": Path(chemins.archives),
        "A_VERIFIER": Path(chemins.a_verifier),
        "doublons": Path(chemins.doublons),
        "documents ecartes": Path(chemins.ecartes),
        "comptable": Path(chemins.comptable),
        "factures annulees": Path(chemins.archives).parent / "factures_annulees",
    }
    for nom, dossier in dossiers.items():
        try:
            verifier_dossier_vidage(dossier)
        except CheminDangereux as exc:
            raise CheminDangereux(f"Dossier « {nom} » : {exc}") from exc

    elements = list(dossiers.items())
    for index, (nom_a, dossier_a) in enumerate(elements):
        for nom_b, dossier_b in elements[index + 1 :]:
            if est_dans(dossier_a, dossier_b) or est_dans(dossier_b, dossier_a):
                raise CheminDangereux(
                    f"Les dossiers « {nom_a} » et « {nom_b} » se chevauchent. "
                    "Choisissez deux dossiers separes."
                )

    # Fichiers de travail : un classeur ne doit jamais ecraser la base ou
    # l'autre classeur, et aucun ne doit etre dans un dossier vide par la
    # remise a zero.
    fichiers = {
        "base de données": Path(chemins.base_db),
        "suivi Excel": Path(chemins.suivi_xlsx),
        "calcul TVA Excel": Path(chemins.tva_xlsx),
    }
    for nom_fichier, fichier in fichiers.items():
        verifier_fichier_travail(fichier, nom_fichier)
        for nom_dossier, dossier in dossiers.items():
            if est_dans(fichier, dossier):
                raise CheminDangereux(
                    f"Le fichier « {nom_fichier} » ne doit pas être dans le dossier "
                    f"« {nom_dossier} », qui est vidé lors d'une remise à zéro."
                )
    noms = list(fichiers.items())
    for index, (nom_a, fichier_a) in enumerate(noms):
        for nom_b, fichier_b in noms[index + 1 :]:
            if est_dans(fichier_a, fichier_b) or est_dans(fichier_b, fichier_a):
                raise CheminDangereux(
                    f"Les fichiers « {nom_a} » et « {nom_b} » se chevauchent. "
                    "Choisissez des emplacements différents."
                )

    if dossier_sauvegardes is not None:
        sauvegardes = _resolu(dossier_sauvegardes)
        verifier_dossier_sauvegarde(sauvegardes)
        for nom, dossier in dossiers.items():
            if est_dans(sauvegardes, dossier) or est_dans(dossier, sauvegardes):
                raise CheminDangereux(
                    f"Le dossier de sauvegarde ne doit pas etre dans « {nom} », "
                    "ni le contenir."
                )
