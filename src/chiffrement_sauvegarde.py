"""Chiffrement authentifie des fichiers de sauvegarde.

Les sauvegardes contiennent la base des factures, les tableaux Excel et les
ecritures comptables. Chaque fichier est chiffre en AES-256-GCM avec une cle
aleatoire de 32 octets, conservee dans `config/cle_sauvegarde.bin` (droits 600).

La cle peut aussi etre fournie par la variable d'environnement
`FACTURE_AUTO_BACKUP_KEY`, en base64. Elle doit alors etre sauvegardee separement
du dossier `sauvegardes/` : sans elle, une copie chiffree ne peut pas etre
restauree.

Le format d'un fichier chiffre est :

    MAGIE (18 octets) | nonce (12 octets) | texte chiffre et authentifie

Un fichier modifie ou dechiffre avec une autre cle est refuse.
"""

from __future__ import annotations

import base64
import hashlib
import os
from pathlib import Path

from cryptography.exceptions import InvalidTag
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

from src import ecriture_atomique
from src.config import CONFIG_DIR

#: Marqueur du format, present en clair au debut du fichier.
MAGIE = b"FACTURE-AUTO-SAUVE-1\n"

#: Taille d'un nonce AES-GCM (96 bits, recommandation NIST).
TAILLE_NONCE = 12

#: Taille de la cle AES-256.
TAILLE_CLE = 32

#: Fichier de cle cree automatiquement au premier chiffrement.
CLE = CONFIG_DIR / "cle_sauvegarde.bin"

#: Variable d'environnement qui remplace le fichier de cle.
VARIABLE_CLE = "FACTURE_AUTO_BACKUP_KEY"


class ErreurChiffrement(RuntimeError):
    """Sauvegarde illisible, cle absente ou fichier altere."""


def _lire_cle_b64(valeur: str) -> bytes:
    try:
        cle = base64.b64decode(valeur.strip(), validate=True)
    except (ValueError, TypeError) as exc:
        raise ErreurChiffrement(
            "La variable FACTURE_AUTO_BACKUP_KEY n'est pas une cle base64 valide."
        ) from exc
    if len(cle) != TAILLE_CLE:
        raise ErreurChiffrement(
            "La variable FACTURE_AUTO_BACKUP_KEY doit contenir exactement 32 octets."
        )
    return cle


def _lire_cle(creer: bool = True) -> bytes:
    """Retourne la cle de chiffrement, en la creant au premier usage."""
    valeur = (os.getenv(VARIABLE_CLE) or "").strip()
    if valeur:
        return _lire_cle_b64(valeur)

    chemin = Path(CLE)
    if chemin.is_file():
        try:
            cle = chemin.read_bytes()
        except OSError as exc:
            raise ErreurChiffrement(
                f"La clé de sauvegarde n'est pas lisible : {chemin}"
            ) from exc
        if len(cle) != TAILLE_CLE:
            raise ErreurChiffrement(
                f"La clé de sauvegarde est invalide : {chemin}"
            )
        return cle

    if not creer:
        raise ErreurChiffrement(
            "La clé de sauvegarde est absente. Elle se trouve normalement dans "
            f"« {chemin} ». Sans elle, la sauvegarde ne peut pas être lue."
        )

    try:
        chemin.parent.mkdir(parents=True, exist_ok=True, mode=0o700)
        try:
            os.chmod(chemin.parent, 0o700)
        except OSError:
            pass
        descripteur = os.open(
            chemin,
            os.O_WRONLY | os.O_CREAT | os.O_EXCL,
            0o600,
        )
        try:
            cle = os.urandom(TAILLE_CLE)
            os.write(descripteur, cle)
            os.fsync(descripteur)
        finally:
            os.close(descripteur)
    except FileExistsError:
        # Course entre deux creations : la cle deja presente est la bonne.
        return _lire_cle(creer=False)
    except OSError as exc:
        raise ErreurChiffrement(
            "Impossible de créer la clé de sauvegarde. Vérifiez les droits du "
            "dossier config."
        ) from exc
    return cle


def empreinte_cle() -> str:
    """Empreinte SHA-256 de la cle, pour detecter une mauvaise cle."""
    return hashlib.sha256(_lire_cle()).hexdigest()


def exporter_cle(destination: Path | str) -> Path:
    """Ecrit une copie autonome de la cle active, avec des droits 600.

    La copie contient la cle brute, comme `config/cle_sauvegarde.bin`. Elle ne
    cree jamais une nouvelle cle : si la cle active est absente, la fonction
    echoue pour ne pas produire une copie inutilisable.
    """
    cible = Path(destination)
    cle = _lire_cle(creer=False)
    if cible.exists():
        try:
            existante = cible.read_bytes()
        except OSError as exc:
            raise ErreurChiffrement(
                f"La copie de clé existante n'est pas lisible : {cible}"
            ) from exc
        if existante != cle:
            raise ErreurChiffrement(
                "Une copie de la clé existe déjà à cet emplacement, et elle est "
                "différente. Choisissez un autre dossier ou renommez l'ancienne "
                "copie."
            )
    try:
        with ecriture_atomique.fichier_temporaire(cible) as temporaire:
            temporaire.write_bytes(cle)
            with temporaire.open("rb") as flux:
                os.fsync(flux.fileno())
            os.chmod(temporaire, 0o600)
            ecriture_atomique.remplacer(temporaire, cible)
    except OSError as exc:
        raise ErreurChiffrement(
            f"Écriture de la copie de la clé impossible : {cible}"
        ) from exc
    return cible


def chiffrer(source: Path | str, destination: Path | str) -> Path:
    """Chiffre un fichier vers `destination` et retourne ce chemin."""
    origine = Path(source)
    cible = Path(destination)
    try:
        contenu = origine.read_bytes()
    except OSError as exc:
        raise ErreurChiffrement(f"Lecture impossible avant chiffrement : {origine}") from exc
    cle = _lire_cle()
    nonce = os.urandom(TAILLE_NONCE)
    try:
        chiffre = AESGCM(cle).encrypt(nonce, contenu, MAGIE)
    except (ValueError, OverflowError) as exc:
        raise ErreurChiffrement("Le chiffrement de la sauvegarde a échoué.") from exc
    try:
        with ecriture_atomique.fichier_temporaire(cible) as temporaire:
            with temporaire.open("wb") as flux:
                flux.write(MAGIE)
                flux.write(nonce)
                flux.write(chiffre)
                flux.flush()
                os.fsync(flux.fileno())
            os.chmod(temporaire, 0o600)
            ecriture_atomique.remplacer(temporaire, cible)
    except OSError as exc:
        raise ErreurChiffrement(f"Écriture de la sauvegarde impossible : {cible}") from exc
    return cible


def est_chiffre(chemin: Path | str) -> bool:
    """Vrai si le fichier commence par le marqueur du format chiffre."""
    try:
        with Path(chemin).open("rb") as flux:
            return flux.read(len(MAGIE)) == MAGIE
    except OSError:
        return False


def dechiffrer_octets(chemin: Path | str) -> bytes:
    """Lit et verifie un fichier chiffre, sans ecrire de copie en clair."""
    source = Path(chemin)
    try:
        contenu = source.read_bytes()
    except OSError as exc:
        raise ErreurChiffrement(f"Fichier de sauvegarde illisible : {source}") from exc
    if not contenu.startswith(MAGIE):
        raise ErreurChiffrement(
            f"Le fichier « {source.name} » n'est pas une sauvegarde chiffrée reconnue."
        )
    reste = contenu[len(MAGIE) :]
    if len(reste) <= TAILLE_NONCE:
        raise ErreurChiffrement(f"Le fichier « {source.name} » est incomplet.")
    nonce = reste[:TAILLE_NONCE]
    chiffre = reste[TAILLE_NONCE:]
    try:
        return AESGCM(_lire_cle(creer=False)).decrypt(nonce, chiffre, MAGIE)
    except InvalidTag as exc:
        raise ErreurChiffrement(
            f"Le fichier « {source.name} » est altéré ou la clé de sauvegarde "
            "n'est pas la bonne."
        ) from exc


def dechiffrer_vers(source: Path | str, destination: Path | str) -> Path:
    """Dechiffre un fichier vers une destination, en une seule ecriture."""
    cible = Path(destination)
    contenu = dechiffrer_octets(source)
    try:
        with ecriture_atomique.fichier_temporaire(cible) as temporaire:
            temporaire.write_bytes(contenu)
            with temporaire.open("rb") as flux:
                os.fsync(flux.fileno())
            os.chmod(temporaire, 0o600)
            ecriture_atomique.remplacer(temporaire, cible)
    except OSError as exc:
        raise ErreurChiffrement(f"Écriture du fichier restauré impossible : {cible}") from exc
    return cible
