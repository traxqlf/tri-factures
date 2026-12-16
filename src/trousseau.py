"""Stockage des cles API dans le trousseau du systeme.

macOS : trousseau d'acces, par la commande systeme ``security``. La valeur est
transmise en hexadecimal sur l'entree standard du mode interactif : elle
n'apparait jamais dans les arguments du processus.
Windows : Gestionnaire d'identifiants, par les fonctions ``advapi32``
(CredWriteW, CredReadW, CredDeleteW) sans dependance supplementaire.

Sur une autre plateforme, aucun backend n'est disponible et l'application
conserve le fichier de reglages comme solution de secours.
"""

from __future__ import annotations

import ctypes
import os
import subprocess
import sys
from typing import Any, Callable, Protocol

SERVICE_GEMINI = "tri-factures-gemini"
SERVICE_CLAUDE = "tri-factures-claude"
COMPTE = "tri-factures"

CHEMIN_SECURITY = "/usr/bin/security"
DELAI_SECURITY = 15.0
#: Le mode interactif de security lit une ligne d'au plus 4096 octets.
LONGUEUR_MAX_COMMANDE_SECURITY = 4000

CRED_TYPE_GENERIC = 1
CRED_PERSIST_LOCAL_MACHINE = 2
ERROR_NOT_FOUND = 1168
TAILLE_MAX_BLOB_WINDOWS = 2560


class ErreurTrousseau(Exception):
    """Le trousseau systeme n'a pas pu etre lu ou modifie."""


class TrousseauIndisponible(ErreurTrousseau):
    """Aucun stockage systeme n'est disponible sur cette plateforme."""


class BackendTrousseau(Protocol):
    def lire(self, service: str, compte: str) -> str | None: ...

    def ecrire(self, service: str, compte: str, secret: str) -> None: ...

    def supprimer(self, service: str, compte: str) -> bool: ...


# ---------------------------------------------------------------------------
# macOS
# ---------------------------------------------------------------------------
def _nom_sur(valeur: str) -> bool:
    """Vrai pour un nom simple, sans espace ni caractere interprete."""
    autorises = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789-_."
    return bool(valeur) and all(caractere in autorises for caractere in valeur)


def _lancer_security(
    args: list[str], entree: str | None = None
) -> subprocess.CompletedProcess[str]:
    try:
        return subprocess.run(
            [CHEMIN_SECURITY, *args],
            input=entree,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=DELAI_SECURITY,
            check=False,
        )
    except (OSError, subprocess.SubprocessError) as exc:
        raise ErreurTrousseau("Commande du trousseau macOS impossible.") from exc


class BackendMacOS:
    """Trousseau d'acces macOS, lu et modifie par ``/usr/bin/security``."""

    def __init__(self, chemin_keychain: str | None = None) -> None:
        if chemin_keychain is not None and not _nom_sur(
            chemin_keychain.replace("/", "").replace(".", "").replace("-", "")
        ):
            raise ErreurTrousseau("Chemin de trousseau macOS invalide.")
        self._chemin_keychain = chemin_keychain

    @staticmethod
    def _verifier_noms(service: str, compte: str) -> None:
        if not (_nom_sur(service) and _nom_sur(compte)):
            raise ErreurTrousseau("Identifiant de trousseau macOS invalide.")

    def _avec_keychain(self, args: list[str]) -> list[str]:
        if self._chemin_keychain:
            return [*args, self._chemin_keychain]
        return args

    def lire(self, service: str, compte: str) -> str | None:
        self._verifier_noms(service, compte)
        resultat = _lancer_security(
            self._avec_keychain(
                ["find-generic-password", "-a", compte, "-s", service, "-w"]
            )
        )
        if resultat.returncode == 44:
            return None
        if resultat.returncode != 0:
            raise ErreurTrousseau(
                f"Lecture du trousseau macOS impossible (code {resultat.returncode})."
            )
        valeur = resultat.stdout.rstrip("\r\n")
        return valeur or None

    def ecrire(self, service: str, compte: str, secret: str) -> None:
        self._verifier_noms(service, compte)
        if not secret:
            raise ErreurTrousseau("Valeur vide refusee par le trousseau macOS.")
        commande = (
            f"add-generic-password -U -a {compte} -s {service} "
            f"-X {secret.encode('utf-8').hex()}"
        )
        if self._chemin_keychain:
            commande += f" {self._chemin_keychain}"
        commande += "\n"
        if len(commande.encode("utf-8")) > LONGUEUR_MAX_COMMANDE_SECURITY:
            raise ErreurTrousseau("Cle trop longue pour le trousseau macOS.")
        resultat = _lancer_security(["-i"], entree=commande)
        if resultat.returncode != 0:
            raise ErreurTrousseau(
                f"Ecriture dans le trousseau macOS impossible (code {resultat.returncode})."
            )

    def supprimer(self, service: str, compte: str) -> bool:
        self._verifier_noms(service, compte)
        resultat = _lancer_security(
            self._avec_keychain(
                ["delete-generic-password", "-a", compte, "-s", service]
            )
        )
        if resultat.returncode == 0:
            return True
        if resultat.returncode == 44:
            return False
        raise ErreurTrousseau(
            f"Suppression dans le trousseau macOS impossible (code {resultat.returncode})."
        )


# ---------------------------------------------------------------------------
# Windows
# ---------------------------------------------------------------------------
#: Types Windows a taille fixe : DWORD fait 4 octets sur Windows comme ailleurs,
#: contrairement a ctypes.wintypes.DWORD (c_ulong) qui fait 8 octets sur macOS.
_DWORD = ctypes.c_uint32
_BOOL = ctypes.c_int
_LPWSTR = ctypes.c_wchar_p


class FILETIME(ctypes.Structure):
    _fields_ = [
        ("dwLowDateTime", _DWORD),
        ("dwHighDateTime", _DWORD),
    ]


class CREDENTIALW(ctypes.Structure):
    _fields_ = [
        ("Flags", _DWORD),
        ("Type", _DWORD),
        ("TargetName", _LPWSTR),
        ("Comment", _LPWSTR),
        ("LastWritten", FILETIME),
        ("CredentialBlobSize", _DWORD),
        ("CredentialBlob", ctypes.POINTER(ctypes.c_ubyte)),
        ("Persist", _DWORD),
        ("AttributeCount", _DWORD),
        ("Attributes", ctypes.c_void_p),
        ("TargetAlias", _LPWSTR),
        ("UserName", _LPWSTR),
    ]


def _derniere_erreur_windows() -> int:
    lecteur = getattr(ctypes, "get_last_error", None)
    if lecteur is None:
        return 0
    return int(lecteur())


def _charger_api_windows() -> Any:
    constructeur = getattr(ctypes, "WinDLL", None)
    if constructeur is None:
        raise ErreurTrousseau("Gestionnaire d'identifiants Windows indisponible.")
    api = constructeur("advapi32", use_last_error=True)
    api.CredWriteW.argtypes = [ctypes.POINTER(CREDENTIALW), _DWORD]
    api.CredWriteW.restype = _BOOL
    api.CredReadW.argtypes = [
        _LPWSTR,
        _DWORD,
        _DWORD,
        ctypes.POINTER(ctypes.POINTER(CREDENTIALW)),
    ]
    api.CredReadW.restype = _BOOL
    api.CredDeleteW.argtypes = [_LPWSTR, _DWORD, _DWORD]
    api.CredDeleteW.restype = _BOOL
    api.CredFree.argtypes = [ctypes.c_void_p]
    api.CredFree.restype = None
    return api


class BackendWindows:
    """Gestionnaire d'identifiants Windows, par ``advapi32`` en ctypes."""

    def __init__(
        self,
        api: Any | None = None,
        lire_erreur: Callable[[], int] | None = None,
    ) -> None:
        self._api = api
        self._lire_erreur = lire_erreur or _derniere_erreur_windows

    def _gestionnaire(self) -> Any:
        if self._api is None:
            self._api = _charger_api_windows()
        return self._api

    def lire(self, service: str, compte: str) -> str | None:
        api = self._gestionnaire()
        pointeur = ctypes.POINTER(CREDENTIALW)()
        if not api.CredReadW(
            service, CRED_TYPE_GENERIC, 0, ctypes.byref(pointeur)
        ):
            code = int(self._lire_erreur())
            if code == ERROR_NOT_FOUND:
                return None
            raise ErreurTrousseau(
                f"Lecture du Gestionnaire d'identifiants impossible (code {code})."
            )
        try:
            credential = pointeur.contents
            taille = int(credential.CredentialBlobSize)
            if taille <= 0:
                return None
            adresse = ctypes.cast(credential.CredentialBlob, ctypes.c_void_p).value
            if adresse is None:
                return None
            brut = ctypes.string_at(adresse, taille)
        finally:
            api.CredFree(pointeur)
        try:
            return brut.decode("utf-16-le")
        except UnicodeDecodeError as exc:
            raise ErreurTrousseau(
                "Valeur du Gestionnaire d'identifiants illisible."
            ) from exc

    def ecrire(self, service: str, compte: str, secret: str) -> None:
        if not secret:
            raise ErreurTrousseau("Valeur vide refusee par le Gestionnaire d'identifiants.")
        blob = secret.encode("utf-16-le")
        if len(blob) > TAILLE_MAX_BLOB_WINDOWS:
            raise ErreurTrousseau(
                "Cle trop longue pour le Gestionnaire d'identifiants Windows."
            )
        api = self._gestionnaire()
        blob_buffer = ctypes.create_string_buffer(blob, len(blob))
        cible_buffer = ctypes.create_unicode_buffer(service)
        compte_buffer = ctypes.create_unicode_buffer(compte)
        credential = CREDENTIALW()
        credential.Flags = 0
        credential.Type = CRED_TYPE_GENERIC
        credential.TargetName = ctypes.cast(cible_buffer, _LPWSTR)
        credential.Comment = None
        credential.CredentialBlobSize = len(blob)
        credential.CredentialBlob = ctypes.cast(
            blob_buffer, ctypes.POINTER(ctypes.c_ubyte)
        )
        credential.Persist = CRED_PERSIST_LOCAL_MACHINE
        credential.AttributeCount = 0
        credential.Attributes = None
        credential.TargetAlias = None
        credential.UserName = ctypes.cast(compte_buffer, _LPWSTR)
        if not api.CredWriteW(ctypes.byref(credential), 0):
            code = int(self._lire_erreur())
            raise ErreurTrousseau(
                f"Ecriture dans le Gestionnaire d'identifiants impossible (code {code})."
            )

    def supprimer(self, service: str, compte: str) -> bool:
        api = self._gestionnaire()
        if api.CredDeleteW(service, CRED_TYPE_GENERIC, 0):
            return True
        code = int(self._lire_erreur())
        if code == ERROR_NOT_FOUND:
            return False
        raise ErreurTrousseau(
            f"Suppression dans le Gestionnaire d'identifiants impossible (code {code})."
        )


# ---------------------------------------------------------------------------
# Façade commune
# ---------------------------------------------------------------------------
class Trousseau:
    """Acces au trousseau du systeme, avec verification apres ecriture."""

    def __init__(
        self, backend: BackendTrousseau | None = None, compte: str = COMPTE
    ) -> None:
        self._backend = backend
        self._compte = compte

    @property
    def disponible(self) -> bool:
        return self._backend is not None

    def _backend_ou_erreur(self) -> BackendTrousseau:
        if self._backend is None:
            raise TrousseauIndisponible(
                "Aucun trousseau systeme n'est disponible sur cette plateforme."
            )
        return self._backend

    def lire(self, service: str) -> str | None:
        backend = self._backend_ou_erreur()
        try:
            return backend.lire(service, self._compte)
        except ErreurTrousseau:
            raise
        except Exception as exc:
            raise ErreurTrousseau("Lecture du trousseau systeme impossible.") from exc

    def ecrire(self, service: str, secret: str) -> None:
        if not secret:
            raise ErreurTrousseau("Valeur vide refusee par le trousseau systeme.")
        backend = self._backend_ou_erreur()
        try:
            backend.ecrire(service, self._compte, secret)
            relu = backend.lire(service, self._compte)
        except ErreurTrousseau:
            raise
        except Exception as exc:
            raise ErreurTrousseau("Ecriture dans le trousseau systeme impossible.") from exc
        if relu != secret:
            raise ErreurTrousseau("Verification du trousseau systeme impossible.")

    def supprimer(self, service: str) -> bool:
        backend = self._backend_ou_erreur()
        try:
            return backend.supprimer(service, self._compte)
        except ErreurTrousseau:
            raise
        except Exception as exc:
            raise ErreurTrousseau("Suppression dans le trousseau systeme impossible.") from exc


def _backend_pour_plateforme(plateforme: str, nom_os: str) -> BackendTrousseau | None:
    if plateforme == "darwin":
        return BackendMacOS()
    if nom_os == "nt":
        return BackendWindows()
    return None


def backend_par_defaut() -> BackendTrousseau | None:
    return _backend_pour_plateforme(sys.platform, os.name)


def trousseau_par_defaut() -> Trousseau:
    return Trousseau(backend_par_defaut())
