"""Tests du rangement des cles API dans le trousseau du systeme."""

from __future__ import annotations

import ctypes
import json
import logging
import subprocess
from pathlib import Path
from typing import Any

import pytest

from src import settings, trousseau
from src.settings import Reglages
from src.trousseau import (
    COMPTE,
    CRED_PERSIST_LOCAL_MACHINE,
    CRED_TYPE_GENERIC,
    CREDENTIALW,
    ERROR_NOT_FOUND,
    SERVICE_CLAUDE,
    SERVICE_GEMINI,
    TAILLE_MAX_BLOB_WINDOWS,
    BackendMacOS,
    BackendWindows,
    ErreurTrousseau,
    Trousseau,
    TrousseauIndisponible,
)


class BackendMemoire:
    """Trousseau en memoire, avec pannes commandables."""

    def __init__(self) -> None:
        self.donnees: dict[str, str] = {}
        self.pannes_lecture: set[str] = set()
        self.pannes_ecriture: set[str] = set()
        self.pannes_verification: set[str] = set()

    def lire(self, service: str, compte: str) -> str | None:
        if service in self.pannes_lecture:
            raise ErreurTrousseau("panne de lecture")
        if service in self.pannes_verification:
            return "valeur-corrompue"
        return self.donnees.get(service)

    def ecrire(self, service: str, compte: str, secret: str) -> None:
        if service in self.pannes_ecriture:
            raise ErreurTrousseau("panne d'ecriture")
        self.donnees[service] = secret

    def supprimer(self, service: str, compte: str) -> bool:
        return self.donnees.pop(service, None) is not None


class GuichetSecurity:
    """Remplace /usr/bin/security pour observer les commandes."""

    def __init__(self) -> None:
        self.appels: list[list[str]] = []
        self.entrees: list[str | None] = []
        self.reponses: list[tuple[int, str, str]] = []

    def __call__(
        self, args: list[str], entree: str | None = None
    ) -> subprocess.CompletedProcess[str]:
        self.appels.append(list(args))
        self.entrees.append(entree)
        code, sortie, erreur = self.reponses.pop(0) if self.reponses else (0, "", "")
        return subprocess.CompletedProcess(
            args=[trousseau.CHEMIN_SECURITY, *args],
            returncode=code,
            stdout=sortie,
            stderr=erreur,
        )


# ---------------------------------------------------------------------------
# Reglages : trousseau prioritaire, fichier en secours
# ---------------------------------------------------------------------------
def test_definir_ia_range_les_cles_dans_le_trousseau(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    fichier = tmp_path / "app_settings.json"
    backend = BackendMemoire()
    reglages = Reglages(fichier, Trousseau(backend=backend))

    with caplog.at_level(logging.DEBUG, logger="src.settings"):
        reglages.definir_ia("gemini", "gem-secret-123456")
        reglages.definir_ia("claude", "sk-ant-secret-987654")

    assert backend.donnees == {
        SERVICE_GEMINI: "gem-secret-123456",
        SERVICE_CLAUDE: "sk-ant-secret-987654",
    }
    texte = fichier.read_text(encoding="utf-8")
    contenu = json.loads(texte)
    assert contenu["cle_api"] == ""
    assert contenu["cle_api_claude"] == ""
    assert "gem-secret-123456" not in texte
    assert "sk-ant-secret-987654" not in texte
    assert "gem-secret-123456" not in caplog.text
    assert "sk-ant-secret-987654" not in caplog.text

    relu = Reglages(fichier, Trousseau(backend=backend))
    assert relu.cle_pour("gemini") == "gem-secret-123456"
    assert relu.cle_pour("claude") == "sk-ant-secret-987654"
    etat = relu.etat_interface()
    assert etat["cle_enregistree"] is True
    assert etat["cle_masquee"].endswith("7654")
    assert "gem-secret" not in json.dumps(etat, ensure_ascii=False)


def test_migration_au_chargement_efface_les_cles_du_fichier(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    fichier = tmp_path / "app_settings.json"
    fichier.write_text(
        json.dumps(
            {
                "fournisseur_ia": "claude",
                "cle_api": "ancienne-gemini",
                "cle_api_claude": "ancienne-claude",
                "dossier_entree": "./entree",
            }
        ),
        encoding="utf-8",
    )
    backend = BackendMemoire()

    with caplog.at_level(logging.DEBUG, logger="src.settings"):
        reglages = Reglages(fichier, Trousseau(backend=backend))

    assert backend.donnees == {
        SERVICE_GEMINI: "ancienne-gemini",
        SERVICE_CLAUDE: "ancienne-claude",
    }
    contenu = json.loads(fichier.read_text(encoding="utf-8"))
    assert contenu["cle_api"] == ""
    assert contenu["cle_api_claude"] == ""
    assert contenu["fournisseur_ia"] == "claude"
    assert reglages.cle_pour() == "ancienne-claude"
    assert "ancienne-gemini" not in caplog.text
    assert "ancienne-claude" not in caplog.text
    assert "Cle API Gemini rangee dans le trousseau du systeme." in caplog.text


def test_cle_deja_presente_dans_le_trousseau_efface_le_fichier(tmp_path: Path) -> None:
    fichier = tmp_path / "app_settings.json"
    fichier.write_text(json.dumps({"cle_api": "meme-cle"}), encoding="utf-8")
    backend = BackendMemoire()
    backend.donnees[SERVICE_GEMINI] = "meme-cle"

    reglages = Reglages(fichier, Trousseau(backend=backend))

    assert reglages.cle_pour("gemini") == "meme-cle"
    assert json.loads(fichier.read_text(encoding="utf-8"))["cle_api"] == ""


def test_le_fichier_recent_remplace_une_ancienne_valeur_du_trousseau(
    tmp_path: Path,
) -> None:
    fichier = tmp_path / "app_settings.json"
    fichier.write_text(json.dumps({"cle_api": "nouvelle-cle"}), encoding="utf-8")
    backend = BackendMemoire()
    backend.donnees[SERVICE_GEMINI] = "ancienne-cle-systeme"

    reglages = Reglages(fichier, Trousseau(backend=backend))

    assert backend.donnees[SERVICE_GEMINI] == "nouvelle-cle"
    assert reglages.cle_pour("gemini") == "nouvelle-cle"
    assert json.loads(fichier.read_text(encoding="utf-8"))["cle_api"] == ""


def test_sans_trousseau_le_fichier_reste_la_solution_de_secours(tmp_path: Path) -> None:
    fichier = tmp_path / "app_settings.json"
    reglages = Reglages(fichier, Trousseau(backend=None))
    reglages.definir_ia("claude", "sk-fallback-1234")

    contenu = json.loads(fichier.read_text(encoding="utf-8"))
    assert contenu["cle_api_claude"] == "sk-fallback-1234"

    relu = Reglages(fichier, Trousseau(backend=None))
    assert relu.cle_pour("claude") == "sk-fallback-1234"


def test_definir_direct_range_aussi_la_cle_dans_le_trousseau(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    fichier = tmp_path / "app_settings.json"
    monkeypatch.setattr(settings, "get_gemini_api_key", lambda: "")
    backend = BackendMemoire()
    reglages = Reglages(fichier, Trousseau(backend=backend))

    reglages.definir("cle_api", "cle-directe-1234")
    reglages.enregistrer()

    assert reglages.cle_pour("gemini") == "cle-directe-1234"
    assert backend.donnees[SERVICE_GEMINI] == "cle-directe-1234"
    assert "cle-directe-1234" not in fichier.read_text(encoding="utf-8")

    reglages.definir("cle_api", "")
    reglages.enregistrer()
    assert SERVICE_GEMINI not in backend.donnees
    assert reglages.cle_pour("gemini") == ""


def test_cle_du_dotenv_reste_lue_sans_etre_recopiee_dans_le_fichier(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    fichier = tmp_path / "app_settings.json"
    monkeypatch.setattr(settings, "get_gemini_api_key", lambda: "env-gemini-secret")
    reglages = Reglages(fichier, Trousseau(backend=None))

    assert reglages.cle_pour("gemini") == "env-gemini-secret"
    assert reglages.cle_pour("claude") == ""
    reglages.definir("tri_tva", "total")
    reglages.enregistrer()

    assert "env-gemini-secret" not in fichier.read_text(encoding="utf-8")


def test_lecture_du_trousseau_en_panne_conserve_le_fichier(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    fichier = tmp_path / "app_settings.json"
    fichier.write_text(json.dumps({"cle_api": "cle-de-secours"}), encoding="utf-8")
    backend = BackendMemoire()
    backend.pannes_lecture.add(SERVICE_GEMINI)

    with caplog.at_level(logging.DEBUG, logger="src.settings"):
        reglages = Reglages(fichier, Trousseau(backend=backend))

    assert reglages.cle_pour("gemini") == "cle-de-secours"
    assert json.loads(fichier.read_text(encoding="utf-8"))["cle_api"] == "cle-de-secours"
    assert "cle-de-secours" not in caplog.text

    # La panne passee, le chargement suivant migre la cle et vide le fichier.
    backend.pannes_lecture.clear()
    relu = Reglages(fichier, Trousseau(backend=backend))
    assert relu.cle_pour("gemini") == "cle-de-secours"
    assert backend.donnees[SERVICE_GEMINI] == "cle-de-secours"
    assert json.loads(fichier.read_text(encoding="utf-8"))["cle_api"] == ""


def test_echec_ecriture_du_trousseau_bascule_sur_le_fichier(
    tmp_path: Path, caplog: pytest.LogCaptureFixture
) -> None:
    fichier = tmp_path / "app_settings.json"
    backend = BackendMemoire()
    backend.donnees[SERVICE_GEMINI] = "ancienne-cle"
    backend.pannes_ecriture.add(SERVICE_GEMINI)
    reglages = Reglages(fichier, Trousseau(backend=backend))
    assert reglages.cle_pour("gemini") == "ancienne-cle"

    with caplog.at_level(logging.DEBUG, logger="src.settings"):
        reglages.definir_ia("gemini", "nouvelle-cle")

    assert reglages.cle_pour("gemini") == "nouvelle-cle"
    assert "nouvelle-cle" in json.loads(fichier.read_text(encoding="utf-8"))["cle_api"]
    assert "nouvelle-cle" not in caplog.text

    # Trousseau retabli : la nouvelle cle du fichier remplace l'ancienne.
    backend.pannes_ecriture.discard(SERVICE_GEMINI)
    relu = Reglages(fichier, Trousseau(backend=backend))
    assert relu.cle_pour("gemini") == "nouvelle-cle"
    assert backend.donnees[SERVICE_GEMINI] == "nouvelle-cle"
    assert json.loads(fichier.read_text(encoding="utf-8"))["cle_api"] == ""


# ---------------------------------------------------------------------------
# Facade Trousseau
# ---------------------------------------------------------------------------
def test_trousseau_indisponible_et_verification() -> None:
    with pytest.raises(TrousseauIndisponible):
        Trousseau(backend=None).lire(SERVICE_GEMINI)

    backend = BackendMemoire()
    backend.pannes_verification.add(SERVICE_GEMINI)
    secret = "secret-a-ne-pas-divulguer"
    with pytest.raises(ErreurTrousseau, match="Verification") as exc:
        Trousseau(backend=backend).ecrire(SERVICE_GEMINI, secret)
    assert secret not in str(exc.value)


def test_trousseau_supprime_et_lit() -> None:
    backend = BackendMemoire()
    facade = Trousseau(backend=backend)
    facade.ecrire(SERVICE_CLAUDE, "sk-test-1234")
    assert facade.lire(SERVICE_CLAUDE) == "sk-test-1234"
    assert facade.supprimer(SERVICE_CLAUDE) is True
    assert facade.supprimer(SERVICE_CLAUDE) is False


def test_backend_par_plateforme() -> None:
    assert isinstance(
        trousseau._backend_pour_plateforme("darwin", "posix"), BackendMacOS
    )
    assert isinstance(
        trousseau._backend_pour_plateforme("win32", "nt"), BackendWindows
    )
    assert trousseau._backend_pour_plateforme("linux", "posix") is None


# ---------------------------------------------------------------------------
# macOS
# ---------------------------------------------------------------------------
def test_macos_lit_supprime_et_gere_absence(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    guichet = GuichetSecurity()
    monkeypatch.setattr(trousseau, "_lancer_security", guichet)
    backend = BackendMacOS()

    guichet.reponses = [(0, "ma-cle-secrete\n", "")]
    assert backend.lire(SERVICE_GEMINI, COMPTE) == "ma-cle-secrete"
    assert guichet.appels[-1] == [
        "find-generic-password",
        "-a",
        COMPTE,
        "-s",
        SERVICE_GEMINI,
        "-w",
    ]

    guichet.reponses = [(44, "", "")]
    assert backend.lire(SERVICE_GEMINI, COMPTE) is None

    guichet.reponses = [(0, "", "")]
    assert backend.supprimer(SERVICE_GEMINI, COMPTE) is True
    assert guichet.appels[-1] == [
        "delete-generic-password",
        "-a",
        COMPTE,
        "-s",
        SERVICE_GEMINI,
    ]

    guichet.reponses = [(44, "", "")]
    assert backend.supprimer(SERVICE_GEMINI, COMPTE) is False


def test_macos_ecrit_sans_cle_dans_les_arguments(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    guichet = GuichetSecurity()
    monkeypatch.setattr(trousseau, "_lancer_security", guichet)
    backend = BackendMacOS()
    secret = "AIza-cle-tres-secrete-123456"

    guichet.reponses = [(0, "", "")]
    backend.ecrire(SERVICE_GEMINI, COMPTE, secret)

    assert guichet.appels == [["-i"]]
    entree = guichet.entrees[0]
    assert entree is not None
    assert secret not in entree
    assert secret.encode("utf-8").hex() in entree
    assert entree.startswith(
        f"add-generic-password -U -a {COMPTE} -s {SERVICE_GEMINI} -X "
    )
    assert entree.endswith("\n")


def test_macos_erreurs_et_cle_trop_longue(monkeypatch: pytest.MonkeyPatch) -> None:
    guichet = GuichetSecurity()
    monkeypatch.setattr(trousseau, "_lancer_security", guichet)
    backend = BackendMacOS()
    secret = "AIza-secrete"

    guichet.reponses = [(36, "", "carte verrouillee")]
    with pytest.raises(ErreurTrousseau, match="code 36") as exc:
        backend.lire(SERVICE_GEMINI, COMPTE)
    assert secret not in str(exc.value)

    guichet.reponses = [(1, "", "refus")]
    with pytest.raises(ErreurTrousseau, match="code 1") as exc:
        backend.ecrire(SERVICE_GEMINI, COMPTE, secret)
    assert secret not in str(exc.value)

    guichet.reponses = [(1, "", "refus")]
    with pytest.raises(ErreurTrousseau, match="code 1"):
        backend.supprimer(SERVICE_GEMINI, COMPTE)

    with pytest.raises(ErreurTrousseau, match="trop longue"):
        backend.ecrire(SERVICE_GEMINI, COMPTE, "x" * 2100)
    with pytest.raises(ErreurTrousseau, match="invalide"):
        backend.lire("service avec espace", COMPTE)


def test_macos_commande_introuvable(monkeypatch: pytest.MonkeyPatch) -> None:
    def introuvable(*_args: object, **_kwargs: object) -> None:
        raise FileNotFoundError("security")

    monkeypatch.setattr(trousseau.subprocess, "run", introuvable)
    with pytest.raises(ErreurTrousseau, match="Commande du trousseau macOS"):
        trousseau._lancer_security(["list-keychains"])


# ---------------------------------------------------------------------------
# Windows (API simulee, aucun acces au vrai Gestionnaire d'identifiants)
# ---------------------------------------------------------------------------
class FauxApiWindows:
    def __init__(self) -> None:
        self.donnees: dict[str, str] = {}
        self.erreur = 0
        self.dernier: CREDENTIALW | None = None
        self._garde: list[Any] = []
        self.appels: list[str] = []

    def CredWriteW(self, pointeur: Any, flags: int) -> int:
        self.appels.append("write")
        credential = pointeur._obj
        self.dernier = credential
        if self.erreur:
            return 0
        taille = int(credential.CredentialBlobSize)
        adresse = ctypes.cast(credential.CredentialBlob, ctypes.c_void_p).value
        brut = ctypes.string_at(adresse, taille) if adresse and taille else b""
        self.donnees[str(credential.TargetName)] = brut.decode("utf-16-le")
        return 1

    def CredReadW(
        self, cible: str, type_: int, flags: int, pointeur_ref: Any
    ) -> int:
        self.appels.append("read")
        if self.erreur:
            return 0
        secret = self.donnees.get(str(cible))
        if secret is None:
            self.erreur = ERROR_NOT_FOUND
            return 0
        blob = secret.encode("utf-16-le")
        blob_buffer = ctypes.create_string_buffer(blob, len(blob))
        cible_buffer = ctypes.create_unicode_buffer(str(cible))
        compte_buffer = ctypes.create_unicode_buffer(COMPTE)
        credential = CREDENTIALW()
        credential.Type = CRED_TYPE_GENERIC
        credential.TargetName = ctypes.cast(cible_buffer, ctypes.c_wchar_p)
        credential.CredentialBlobSize = len(blob)
        credential.CredentialBlob = ctypes.cast(
            blob_buffer, ctypes.POINTER(ctypes.c_ubyte)
        )
        credential.UserName = ctypes.cast(compte_buffer, ctypes.c_wchar_p)
        self._garde = [blob_buffer, cible_buffer, compte_buffer, credential]
        ref = ctypes.cast(pointeur_ref, ctypes.POINTER(ctypes.c_void_p))
        ref[0] = ctypes.cast(ctypes.pointer(credential), ctypes.c_void_p)
        return 1

    def CredDeleteW(self, cible: str, type_: int, flags: int) -> int:
        self.appels.append("delete")
        if self.erreur:
            return 0
        if str(cible) in self.donnees:
            del self.donnees[str(cible)]
            return 1
        self.erreur = ERROR_NOT_FOUND
        return 0

    def CredFree(self, pointeur: Any) -> None:
        self.appels.append("free")


def _backend_windows() -> tuple[BackendWindows, FauxApiWindows]:
    api = FauxApiWindows()
    return BackendWindows(api=api, lire_erreur=lambda: api.erreur), api


def test_structure_windows_compatible_64_bits() -> None:
    if ctypes.sizeof(ctypes.c_void_p) != 8:
        pytest.skip("Disposition Windows x64 verifiee sur une plateforme 64 bits.")
    assert ctypes.sizeof(ctypes.c_uint32) == 4
    assert ctypes.sizeof(CREDENTIALW) == 80
    assert CREDENTIALW.Flags.offset == 0
    assert CREDENTIALW.Type.offset == 4
    assert CREDENTIALW.TargetName.offset == 8
    assert CREDENTIALW.Comment.offset == 16
    assert CREDENTIALW.LastWritten.offset == 24
    assert CREDENTIALW.CredentialBlobSize.offset == 32
    assert CREDENTIALW.CredentialBlob.offset == 40
    assert CREDENTIALW.Persist.offset == 48
    assert CREDENTIALW.AttributeCount.offset == 52
    assert CREDENTIALW.Attributes.offset == 56
    assert CREDENTIALW.TargetAlias.offset == 64
    assert CREDENTIALW.UserName.offset == 72


def test_windows_ecrit_lit_et_supprime() -> None:
    backend, api = _backend_windows()
    secret = "clé-secrète-é"

    backend.ecrire(SERVICE_GEMINI, COMPTE, secret)
    assert api.dernier is not None
    assert api.dernier.Type == CRED_TYPE_GENERIC
    assert api.dernier.Persist == CRED_PERSIST_LOCAL_MACHINE
    assert api.dernier.TargetName == SERVICE_GEMINI
    assert api.dernier.UserName == COMPTE
    assert api.dernier.CredentialBlobSize == len(secret.encode("utf-16-le"))
    assert backend.lire(SERVICE_GEMINI, COMPTE) == secret

    assert backend.supprimer(SERVICE_GEMINI, COMPTE) is True
    assert backend.supprimer(SERVICE_GEMINI, COMPTE) is False
    assert backend.lire(SERVICE_GEMINI, COMPTE) is None


def test_windows_erreurs_et_taille_maximale() -> None:
    backend, api = _backend_windows()
    api.erreur = 5

    with pytest.raises(ErreurTrousseau, match="code 5"):
        backend.ecrire(SERVICE_CLAUDE, COMPTE, "sk-test")
    with pytest.raises(ErreurTrousseau, match="code 5"):
        backend.lire(SERVICE_CLAUDE, COMPTE)
    with pytest.raises(ErreurTrousseau, match="code 5"):
        backend.supprimer(SERVICE_CLAUDE, COMPTE)

    api.erreur = 0
    trop_long = "x" * (TAILLE_MAX_BLOB_WINDOWS // 2 + 1)
    with pytest.raises(ErreurTrousseau, match="trop longue"):
        backend.ecrire(SERVICE_CLAUDE, COMPTE, trop_long)
