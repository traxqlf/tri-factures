"""Tests de src/outlook_fetcher.py et src/planificateur.py.

Tous les accès réseau, le jeton Outlook et les commandes système sont simulés.
Aucun fichier réel du projet n'est modifié.
"""

from __future__ import annotations

import io
import json
import urllib.error
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace

import pytest

from src import outlook_fetcher as of
from src import planificateur as pl


# ---------------------------------------------------------------------------
# Outils communs Outlook
# ---------------------------------------------------------------------------
class ReponseFactice:
    def __init__(self, contenu: bytes) -> None:
        self.contenu = contenu

    def read(self, _taille: int | None = None) -> bytes:
        return self.contenu

    def __enter__(self) -> "ReponseFactice":
        return self

    def __exit__(self, *_args: object) -> None:
        return None


def _http_error(code: int, corps: bytes = b"") -> urllib.error.HTTPError:
    return urllib.error.HTTPError(
        "https://exemple.invalid", code, "erreur", {}, io.BytesIO(corps)
    )


@pytest.fixture
def outlook_isole(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """Isole le jeton, les dossiers et la mémoire des mails dans tmp_path."""
    monkeypatch.setattr(of, "OUTLOOK_JETON", tmp_path / "outlook_token.json")
    monkeypatch.setattr(of, "FICHIER_DOSSIERS", tmp_path / "outlook_dossiers.json")
    monkeypatch.setattr(of, "FICHIER_VUS", tmp_path / "outlook_vus.json")
    monkeypatch.setattr(of, "CONFIG_DIR", tmp_path)
    return tmp_path


# ---------------------------------------------------------------------------
# HTTP et erreurs Microsoft
# ---------------------------------------------------------------------------
def test_requete_json_succes(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(
        of.urllib.request,
        "urlopen",
        lambda *_a, **_k: ReponseFactice(b'{"valeur": 3}'),
    )
    assert of._requete_json("https://exemple.invalid") == {"valeur": 3}


def test_requete_json_vide_et_invalide(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(of.urllib.request, "urlopen", lambda *_a, **_k: ReponseFactice(b""))
    assert of._requete_json("https://exemple.invalid") == {}
    monkeypatch.setattr(of.urllib.request, "urlopen", lambda *_a, **_k: ReponseFactice(b"pas json"))
    with pytest.raises(RuntimeError, match="illisible"):
        of._requete_json("https://exemple.invalid")


def test_requete_json_http_et_reseau(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(of.time, "sleep", lambda _duree: None)

    def erreur(*_a: object, **_k: object) -> ReponseFactice:
        raise _http_error(403, b'{"error":"acces_refuse","error_description":"interdit"}')

    monkeypatch.setattr(of.urllib.request, "urlopen", erreur)
    with pytest.raises(RuntimeError, match="refusé"):
        of._requete_json("https://exemple.invalid")

    def reseau(*_a: object, **_k: object) -> ReponseFactice:
        raise urllib.error.URLError("coupure")

    monkeypatch.setattr(of.urllib.request, "urlopen", reseau)
    with pytest.raises(RuntimeError, match="Pas de connexion"):
        of._requete_json("https://exemple.invalid")


@pytest.mark.parametrize(
    ("code", "corps", "attendu"),
    [
        (401, b'{"error":"invalid_client"}', "identifiant d'application"),
        (401, b"", "expiré"),
        (403, b"", "refusé"),
        (429, b"", "limite"),
        (500, b'{"error":"serveur"}', "500"),
        (400, b'{"error":"device_code"}', "demande de code"),
    ],
)
def test_erreur_lisible(code: int, corps: bytes, attendu: str) -> None:
    erreur = of._erreur_lisible(_http_error(code, corps))
    assert isinstance(erreur, RuntimeError)
    assert attendu.lower() in str(erreur).lower()


def test_telecharger(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(of.urllib.request, "urlopen", lambda *_a, **_k: ReponseFactice(b"%PDF"))
    assert of._telecharger("https://exemple.invalid", "jeton") == b"%PDF"

    def refus(*_a: object, **_k: object) -> ReponseFactice:
        raise _http_error(401)

    monkeypatch.setattr(of.urllib.request, "urlopen", refus)
    with pytest.raises(RuntimeError, match="expiré"):
        of._telecharger("https://exemple.invalid", "jeton")


# ---------------------------------------------------------------------------
# Jeton et configuration
# ---------------------------------------------------------------------------
def test_jeton_lecture_ecriture_suppression(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(of, "get_outlook_client_id", lambda: "client")
    assert of.est_configure() is True
    monkeypatch.setattr(of, "get_outlook_client_id", lambda: "")
    assert of.est_configure() is False

    assert of.charger_jeton() == {}
    assert of.est_connecte() is False
    of._ecrire_jeton({"refresh_token": "r", "adresse": "a@b.fr"})
    assert of.charger_jeton()["adresse"] == "a@b.fr"
    assert of.lire_adresse() == "a@b.fr"
    assert of.est_connecte() is True
    of.oublier_jeton()
    assert of.chemin_jeton().exists() is False
    of.oublier_jeton()


def test_jeton_corrompu(outlook_isole: Path) -> None:
    of.chemin_jeton().parent.mkdir(parents=True, exist_ok=True)
    of.chemin_jeton().write_text("{invalide", encoding="utf-8")
    assert of.charger_jeton() == {}
    of.chemin_jeton().write_text("[]", encoding="utf-8")
    assert of.charger_jeton() == {}


def test_dossiers_surveilles(outlook_isole: Path) -> None:
    assert of.dossiers_surveilles() == []
    of.FICHIER_DOSSIERS.write_text("pas json", encoding="utf-8")
    assert of.dossiers_surveilles() == []
    of.FICHIER_DOSSIERS.write_text(
        json.dumps(
            [
                {"id": "inbox", "nom": "Réception"},
                {"id": "inbox", "nom": "Doublon"},
                {"id": "", "nom": "Sans id"},
                "invalide",
                {"id": "archives"},
            ]
        ),
        encoding="utf-8",
    )
    assert of.dossiers_surveilles() == [
        {"id": "inbox", "nom": "Réception"},
        {"id": "inbox", "nom": "Doublon"},
        {"id": "archives", "nom": "Dossier"},
    ]


def test_definir_dossiers_surveilles(outlook_isole: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    of.definir_dossiers_surveilles(
        [
            {"id": "inbox", "nom": "Réception"},
            {"id": "inbox", "nom": "Doublon"},
            {"id": "", "nom": "Sans id"},
            "invalide",
        ]
    )
    assert of.dossiers_surveilles() == [{"id": "inbox", "nom": "Réception"}]

    def refus(_self: Path, *_args: object, **_kwargs: object) -> None:
        raise OSError("disque")

    monkeypatch.setattr(Path, "write_text", refus)
    of.definir_dossiers_surveilles([{"id": "x"}])


# ---------------------------------------------------------------------------
# Flux code d'appareil
# ---------------------------------------------------------------------------
def test_demander_code(outlook_isole: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(of, "get_outlook_client_id", lambda: "")
    with pytest.raises(of.OutlookNonConfigure):
        of.demander_code()

    monkeypatch.setattr(of, "get_outlook_client_id", lambda: "client")
    monkeypatch.setattr(
        of,
        "_requete_json",
        lambda *_a, **_k: {
            "device_code": "dev",
            "user_code": "ABC",
            "verification_uri": "https://microsoft.invalid",
            "expires_in": 30,
        },
    )
    code = of.demander_code()
    assert code["device_code"] == "dev"
    assert code["verification_uri"] == "https://microsoft.invalid"

    monkeypatch.setattr(of, "_requete_json", lambda *_a, **_k: {})
    with pytest.raises(RuntimeError, match="code de connexion"):
        of.demander_code("client")


def test_attendre_autorisation_succes(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(of.time, "sleep", lambda _s: None)
    monkeypatch.setattr(of.time, "monotonic", lambda: 0.0)
    monkeypatch.setattr(of, "_requete_json", lambda *_a, **_k: {"access_token": "a", "refresh_token": "r"})
    monkeypatch.setattr(
        of,
        "_memoriser",
        lambda reponse, client: {"adresse": "a@b.fr", **reponse},
    )
    resultat = of.attendre_autorisation(
        {"device_code": "dev", "expires_in": 10, "interval": 2}, "client"
    )
    assert resultat["access_token"] == "a"


def test_attendre_autorisation_erreurs(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(of.time, "sleep", lambda _s: None)
    monkeypatch.setattr(of.time, "monotonic", lambda: 0.0)
    appels = iter(
        [
            RuntimeError("authorization_pending"),
            RuntimeError("slow_down"),
            {"access_token": "a"},
        ]
    )

    def reponse(*_a: object, **_k: object) -> dict[str, object]:
        valeur = next(appels)
        if isinstance(valeur, BaseException):
            raise valeur
        return valeur

    monkeypatch.setattr(of, "_requete_json", reponse)
    monkeypatch.setattr(of, "_memoriser", lambda reponse, client: reponse)
    assert of.attendre_autorisation(
        {"device_code": "dev", "expires_in": 10, "interval": 2}, "client"
    )["access_token"] == "a"

    for message, attendu in (
        ("expired_token", "expiré"),
        ("declined", "refusée"),
        ("autre", "autre"),
    ):
        monkeypatch.setattr(of.time, "monotonic", lambda: 0.0)
        monkeypatch.setattr(
            of,
            "_requete_json",
            lambda *_a, message=message, **_k: (_ for _ in ()).throw(RuntimeError(message)),
        )
        with pytest.raises(RuntimeError, match=attendu):
            of.attendre_autorisation(
                {"device_code": "dev", "expires_in": 10, "interval": 2}, "client"
            )


def test_attendre_autorisation_expire(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    instants = iter([100.0, 102.0])
    monkeypatch.setattr(of.time, "monotonic", lambda: next(instants))
    monkeypatch.setattr(of.time, "sleep", lambda _s: None)
    monkeypatch.setattr(of, "_requete_json", lambda *_a, **_k: {})
    with pytest.raises(RuntimeError, match="expiré"):
        of.attendre_autorisation({"device_code": "dev", "expires_in": 1}, "client")


def test_memoriser_et_adresse(outlook_isole: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    adresse_originale = of._adresse_boite
    monkeypatch.setattr(of, "_adresse_boite", lambda _jeton: "moi@example.fr")
    jeton = of._memoriser(
        {"access_token": "a", "refresh_token": "r", "expires_in": 60}, "client"
    )
    assert jeton["adresse"] == "moi@example.fr"
    assert of.charger_jeton()["client_id"] == "client"

    monkeypatch.setattr(of, "_adresse_boite", adresse_originale)
    monkeypatch.setattr(
        of,
        "_requete_json",
        lambda *_a, **_k: {"mail": "", "userPrincipalName": "pro@example.fr"},
    )
    assert of._adresse_boite("a") == "pro@example.fr"
    monkeypatch.setattr(
        of,
        "_requete_json",
        lambda *_a, **_k: (_ for _ in ()).throw(RuntimeError("profil")),
    )
    assert of._adresse_boite("a") == ""


def test_jeton_valide(outlook_isole: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    with pytest.raises(RuntimeError, match="Aucune boîte"):
        of.jeton_valide()

    of._ecrire_jeton({"access_token": "valide", "expires_at": 10**12})
    assert of.jeton_valide() == "valide"

    of._ecrire_jeton({"access_token": "vieux", "expires_at": 0, "refresh_token": "r", "client_id": "c"})
    monkeypatch.setattr(of, "_requete_json", lambda *_a, **_k: {"access_token": "neuf", "expires_in": 60})
    assert of.jeton_valide() == "neuf"

    of._ecrire_jeton({"access_token": "vieux", "expires_at": 0, "refresh_token": "r", "client_id": "c"})
    monkeypatch.setattr(of, "_requete_json", lambda *_a, **_k: (_ for _ in ()).throw(RuntimeError("expire")))
    with pytest.raises(RuntimeError, match="reconnectez"):
        of.jeton_valide()
    assert of.charger_jeton() == {}

    of._ecrire_jeton({"access_token": "", "expires_at": 0, "refresh_token": "", "client_id": ""})
    with pytest.raises(RuntimeError, match="reconnectez"):
        of.jeton_valide()


# ---------------------------------------------------------------------------
# Noms, chemins et messages
# ---------------------------------------------------------------------------
def test_noms_et_chemins(tmp_path: Path) -> None:
    assert of._nom_fichier_sur("../../facture été.pdf") == "facture_été.pdf"
    assert of._nom_fichier_sur("!!!") == "piece_jointe.pdf"
    assert len(of._nom_fichier_sur("a" * 200 + ".pdf")) <= of.LONGUEUR_NOM_FICHIER
    libre = of._chemin_libre(tmp_path, "f.pdf")
    assert libre == tmp_path / "f.pdf"
    libre.write_bytes(b"x")
    assert of._chemin_libre(tmp_path, "f.pdf") == tmp_path / "f__1.pdf"


def test_ressemble_a_une_facture() -> None:
    assert of._ressemble_a_une_facture({"subject": "Votre FACTURE"}) is True
    assert of._ressemble_a_une_facture({"bodyPreview": "facture jointe"}) is True
    assert of._ressemble_a_une_facture({"subject": "newsletter"}) is False


def test_messages_a_examiner(monkeypatch: pytest.MonkeyPatch) -> None:
    appels: list[str] = []

    def reponse(url: str, **_kwargs: object) -> dict[str, object]:
        appels.append(url)
        if len(appels) == 1:
            return {
                "value": [
                    {"id": "1", "subject": "Facture"},
                    {"id": "2", "subject": "Déjà vu"},
                ],
                "@odata.nextLink": "https://exemple.invalid/page2",
            }
        return {"value": [{"id": "3", "subject": "Facture"}]}

    monkeypatch.setattr(of, "_requete_json", reponse)
    messages = of._messages_a_examiner("jeton", 2, "inbox", "2025-01", {"2"})
    assert [message["id"] for message in messages] == ["1", "3"]
    assert len(appels) == 2
    assert "2025-01-01T00%3A00%3A00Z" in appels[0]


def test_dossiers_reception_et_examen(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(of, "_requete_json", lambda *_a, **_k: {"id": "inbox", "displayName": "Boîte"})
    assert of._dossier_reception("jeton") == {"id": "inbox", "nom": "Boîte"}

    monkeypatch.setattr(of, "dossiers_surveilles", lambda: [{"id": "x", "nom": "X"}])
    assert of._dossiers_a_examiner("jeton") == [{"id": "x", "nom": "X"}]

    monkeypatch.setattr(of, "dossiers_surveilles", lambda: [])
    monkeypatch.setattr(of, "_dossier_reception", lambda _j: {"id": "inbox", "nom": "Boîte"})
    assert of._dossiers_a_examiner("jeton") == [{"id": "inbox", "nom": "Boîte"}]

    monkeypatch.setattr(
        of,
        "_dossier_reception",
        lambda _j: (_ for _ in ()).throw(RuntimeError("indisponible")),
    )
    assert of._dossiers_a_examiner("jeton")[0]["id"] == "inbox"


def test_lister_sous_dossiers(monkeypatch: pytest.MonkeyPatch) -> None:
    def reponse(url: str, **_kwargs: object) -> dict[str, object]:
        if "childFolders" in url:
            return {"value": [{"id": "enfant", "displayName": "Enfant"}]}
        return {
            "value": [
                {"id": "inbox", "displayName": "Réception", "wellKnownName": "inbox"},
                {"id": "sent", "displayName": "Envoyés", "wellKnownName": "sentitems"},
                {
                    "id": "parent",
                    "displayName": "Parent",
                    "childFolderCount": 1,
                    "totalItemCount": 4,
                },
                {"displayName": "Sans id"},
            ]
        }

    monkeypatch.setattr(of, "_requete_json", reponse)
    trouves: list[dict[str, object]] = []
    of._lister_sous_dossiers("jeton", None, "", 0, trouves)
    assert {d["id"] for d in trouves} == {"inbox", "parent", "enfant"}
    assert any(d["defaut"] for d in trouves if d["id"] == "inbox")


def test_dossiers_disponibles(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(of, "jeton_valide", lambda: "jeton")
    monkeypatch.setattr(
        of,
        "_lister_sous_dossiers",
        lambda _j, _p, _c, _d, trouves: trouves.append({"id": "inbox"}),
    )
    assert of.dossiers_disponibles() == [{"id": "inbox"}]


# ---------------------------------------------------------------------------
# Récupération des factures
# ---------------------------------------------------------------------------
def test_recuperer_factures_non_configure(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(of, "est_configure", lambda: False)
    with pytest.raises(of.OutlookNonConfigure):
        of.recuperer_factures(outlook_isole / "entree")
    monkeypatch.setattr(of, "est_configure", lambda: True)
    monkeypatch.setattr(of, "est_connecte", lambda: False)
    with pytest.raises(RuntimeError, match="connectée"):
        of.recuperer_factures(outlook_isole / "entree")


def test_recuperer_factures_complet(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    destination = outlook_isole / "entree"
    monkeypatch.setattr(of, "est_configure", lambda: True)
    monkeypatch.setattr(of, "est_connecte", lambda: True)
    monkeypatch.setattr(of, "jeton_valide", lambda: "jeton")
    monkeypatch.setattr(of, "_dossiers_a_examiner", lambda _j: [{"id": "inbox", "nom": "Boîte"}])
    monkeypatch.setattr(
        of,
        "_messages_a_examiner",
        lambda *_a, **_k: [
            {"id": "m1", "subject": "Facture", "bodyPreview": ""},
            {"id": "m2", "subject": "Newsletter", "bodyPreview": ""},
        ],
    )
    monkeypatch.setattr(
        of,
        "_pieces_jointes",
        lambda _j, mid: [
            {"id": "a1", "name": "facture.pdf", "contentType": "application/pdf", "size": 10},
            {"id": "a2", "name": "archive.zip", "contentType": "application/zip", "size": 10},
            {"id": "a3", "name": "note.txt", "contentType": "text/plain", "size": 10},
            {"id": "a4", "name": "trop.pdf", "contentType": "application/pdf", "size": 10**9},
        ],
    )
    monkeypatch.setattr(of, "_telecharger", lambda _url, _jeton: b"%PDF contenu")
    fichiers = of.recuperer_factures(destination, limite=10)
    assert {f.name for f in fichiers} == {"facture.pdf", "archive.zip"}
    assert all(f.is_file() for f in fichiers)
    assert of.dossiers_surveilles() == []


def test_recuperer_factures_erreurs_et_filtres(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    destination = outlook_isole / "entree"
    monkeypatch.setattr(of, "est_configure", lambda: True)
    monkeypatch.setattr(of, "est_connecte", lambda: True)
    monkeypatch.setattr(of, "jeton_valide", lambda: "jeton")
    monkeypatch.setattr(of, "_dossiers_a_examiner", lambda _j: [{"id": "inbox", "nom": "Boîte"}])
    monkeypatch.setattr(of, "_messages_a_examiner", lambda *_a, **_k: [{"id": "m1", "subject": "Facture"}])
    monkeypatch.setattr(
        of,
        "_pieces_jointes",
        lambda _j, _m: [
            {"id": "a1", "name": "facture.pdf", "contentType": "application/pdf", "size": 10},
        ],
    )
    monkeypatch.setattr(
        of, "_telecharger", lambda _u, _j: (_ for _ in ()).throw(RuntimeError("coupure"))
    )
    assert of.recuperer_factures(destination) == []

    monkeypatch.setattr(of, "_telecharger", lambda _u, _j: b"pas un pdf")
    assert of.recuperer_factures(destination) == []

    monkeypatch.setattr(of, "_messages_a_examiner", lambda *_a, **_k: (_ for _ in ()).throw(RuntimeError("dossier")))
    with pytest.raises(RuntimeError, match="dossier"):
        of.recuperer_factures(destination)


def test_recuperer_factures_sans_mail(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(of, "est_configure", lambda: True)
    monkeypatch.setattr(of, "est_connecte", lambda: True)
    monkeypatch.setattr(of, "jeton_valide", lambda: "jeton")
    monkeypatch.setattr(of, "_dossiers_a_examiner", lambda _j: [{"id": "inbox", "nom": "Boîte"}])
    monkeypatch.setattr(of, "_messages_a_examiner", lambda *_a, **_k: [])
    assert of.recuperer_factures(outlook_isole / "entree") == []


def test_etat_interface(outlook_isole: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    of._ecrire_jeton({"access_token": "a", "adresse": "moi@example.fr"})
    monkeypatch.setattr(of, "est_configure", lambda: True)
    monkeypatch.setattr(of, "dossiers_surveilles", lambda: [{"id": "inbox", "nom": "Boîte"}])
    etat = of.etat_interface()
    assert etat["outlook_disponible"] is True
    assert etat["outlook_connecte"] is True
    assert etat["outlook_adresse"] == "moi@example.fr"
    assert etat["outlook_dossiers"] == [{"id": "inbox", "nom": "Boîte"}]


# ---------------------------------------------------------------------------
# Planificateur : état et helpers
# ---------------------------------------------------------------------------
def test_disponibilite_et_helpers(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(pl.sys, "platform", "darwin")
    assert pl.disponible() is True
    monkeypatch.setattr(pl.sys, "platform", "win32")
    assert pl.disponible() is True
    monkeypatch.setattr(pl.sys, "platform", "linux")
    assert pl.disponible() is False
    assert pl._ps_texte("l'heure") == "'l''heure'"
    assert pl._domaine().startswith("gui/")


def test_texte_xml_et_python(monkeypatch: pytest.MonkeyPatch) -> None:
    assert "2026" in pl._texte_xml("<StartBoundary>2026</StartBoundary>".encode("utf-16-le"))
    assert pl._texte_xml(b"<x>ok</x>") == "<x>ok</x>"
    monkeypatch.setattr(pl.sys, "executable", "/usr/bin/python3")
    assert pl._python_sans_console().endswith("python3")


def test_commandes_systeme_simulees(monkeypatch: pytest.MonkeyPatch) -> None:
    class Fini:
        returncode = 0
        stdout = b"<xml>ok</xml>"
        stderr = b""

    monkeypatch.setattr(pl.subprocess, "run", lambda *_a, **_k: Fini())
    assert pl._schtasks(["/Query"]) == (0, b"<xml>ok</xml>")
    assert pl._launchctl(["print"]).returncode == 0
    assert pl._powershell("Get-Date").returncode == 0

    def panne(*_a: object, **_k: object) -> object:
        raise OSError("absent")

    monkeypatch.setattr(pl.subprocess, "run", panne)
    assert pl._schtasks(["/Query"]) == (1, b"")
    assert pl._launchctl(["print"]) is None
    assert pl._powershell("x") is None


def test_fenetre_et_resultat_windows(monkeypatch: pytest.MonkeyPatch) -> None:
    assert isinstance(pl._SANS_FENETRE, int)
    monkeypatch.setattr(pl, "_schtasks", lambda _a: (0, b""))
    assert pl._actif_windows() is True
    monkeypatch.setattr(pl, "_schtasks", lambda _a: (1, b""))
    assert pl._actif_windows() is False
    assert pl._heure_windows() == pl.HEURE_DEFAUT


def test_heure_windows_xml(monkeypatch: pytest.MonkeyPatch) -> None:
    xml = "<Task><StartBoundary>2026-01-01T07:35:00</StartBoundary></Task>".encode()
    monkeypatch.setattr(pl, "_schtasks", lambda _a: (0, xml))
    assert pl._heure_windows() == (7, 35)
    monkeypatch.setattr(pl, "_schtasks", lambda _a: (0, b"<sans-heure>"))
    assert pl._heure_windows() == pl.HEURE_DEFAUT


def test_activer_windows(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    monkeypatch.setattr(pl, "LOG_DIR", tmp_path)
    monkeypatch.setattr(pl, "_powershell", lambda _s: SimpleNamespace(returncode=0, stdout="", stderr=""))
    monkeypatch.setattr(pl, "_actif_windows", lambda: True)
    ok, message = pl._activer_windows(18, 0)
    assert ok is True and "18:00" in message

    monkeypatch.setattr(pl, "_actif_windows", lambda: False)
    assert pl._activer_windows(18, 0)[0] is False
    monkeypatch.setattr(pl, "_powershell", lambda _s: None)
    assert pl._activer_windows(18, 0)[0] is False


def test_desactiver_windows(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(pl, "_powershell", lambda _s: SimpleNamespace(returncode=0, stdout="", stderr=""))
    monkeypatch.setattr(pl, "_actif_windows", lambda: False)
    assert pl._desactiver_windows()[0] is True
    monkeypatch.setattr(pl, "_actif_windows", lambda: True)
    assert pl._desactiver_windows()[0] is False
    monkeypatch.setattr(pl, "_powershell", lambda _s: None)
    assert pl._desactiver_windows()[0] is False


# ---------------------------------------------------------------------------
# Planificateur : launchctl et activation
# ---------------------------------------------------------------------------
def test_actif_et_heure_macos(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    plist = tmp_path / "agent.plist"
    monkeypatch.setattr(pl, "PLIST", plist)
    monkeypatch.setattr(pl.sys, "platform", "darwin")
    monkeypatch.setattr(pl, "_launchctl", lambda _a: SimpleNamespace(returncode=0))
    assert pl.actif() is False
    plist.write_bytes(b"plist")
    assert pl.actif() is True
    monkeypatch.setattr(pl, "_launchctl", lambda _a: None)
    assert pl.actif() is False
    monkeypatch.setattr(pl, "disponible", lambda: False)
    assert pl.actif() is False


def test_heure_macos(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    plist = tmp_path / "agent.plist"
    monkeypatch.setattr(pl, "PLIST", plist)
    assert pl.heure() == pl.HEURE_DEFAUT
    plist.write_bytes(b"invalide")
    assert pl.heure() == pl.HEURE_DEFAUT
    contenu = {"StartCalendarInterval": {"Hour": 7, "Minute": 35}}
    plist.write_bytes(pl.plistlib.dumps(contenu))
    assert pl.heure() == (7, 35)


def test_charger_et_decharger(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    monkeypatch.setattr(pl, "PLIST", tmp_path / "agent.plist")
    appels: list[list[str]] = []
    monkeypatch.setattr(pl, "_launchctl", lambda args: appels.append(args) or SimpleNamespace(returncode=1, stderr="", stdout=""))
    assert pl._charger() is False
    assert [appel[0] for appel in appels] == ["bootstrap", "load"]

    appels.clear()
    monkeypatch.setattr(pl, "_launchctl", lambda args: appels.append(args) or SimpleNamespace(returncode=0))
    assert pl._charger() is True
    assert appels[0][0] == "bootstrap"

    monkeypatch.setattr(pl, "_launchctl", lambda _a: None)
    assert pl._charger() is False
    pl._decharger()


def test_activer_macos(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setattr(pl.sys, "platform", "darwin")
    monkeypatch.setattr(pl, "AGENTS_DIR", tmp_path / "agents")
    monkeypatch.setattr(pl, "LOG_DIR", tmp_path / "logs")
    monkeypatch.setattr(pl, "PLIST", tmp_path / "agents" / "agent.plist")
    monkeypatch.setattr(pl, "_decharger", lambda: None)
    monkeypatch.setattr(pl, "_charger", lambda: True)
    ok, message = pl.activer(18, 30)
    assert ok is True and "18:30" in message
    assert pl.PLIST.is_file()

    monkeypatch.setattr(pl, "_charger", lambda: False)
    ok, _ = pl.activer(9, 5)
    assert ok is False
    assert not pl.PLIST.exists()


def test_activer_validation(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(pl, "disponible", lambda: False)
    assert pl.activer(18, 0)[0] is False
    monkeypatch.setattr(pl, "disponible", lambda: True)
    monkeypatch.setattr(pl, "heure", lambda: (18, 0))
    assert pl.activer("invalide", 0)[0] is False
    assert pl.activer(24, 0)[0] is False
    assert pl.activer(18, 60)[0] is False


def test_activer_macos_ecriture_impossible(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setattr(pl, "disponible", lambda: True)
    monkeypatch.setattr(pl.sys, "platform", "darwin")
    monkeypatch.setattr(pl, "AGENTS_DIR", tmp_path / "agents")
    monkeypatch.setattr(pl, "LOG_DIR", tmp_path / "logs")
    monkeypatch.setattr(pl, "PLIST", tmp_path / "agents" / "agent.plist")
    monkeypatch.setattr(pl.plistlib, "dump", lambda *_a, **_k: (_ for _ in ()).throw(OSError("disque")))
    assert pl.activer(18, 0)[0] is False


def test_desactiver_macos(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    plist = tmp_path / "agent.plist"
    plist.write_bytes(b"x")
    monkeypatch.setattr(pl, "PLIST", plist)
    monkeypatch.setattr(pl, "_decharger", lambda: None)
    monkeypatch.setattr(pl, "actif", lambda: False)
    assert pl.desactiver()[0] is True
    assert not plist.exists()

    plist.write_bytes(b"x")
    monkeypatch.setattr(pl, "actif", lambda: True)
    assert pl.desactiver()[0] is False


# ---------------------------------------------------------------------------
# Planificateur : compte rendu
# ---------------------------------------------------------------------------
def test_texte_resume_et_notifications(monkeypatch: pytest.MonkeyPatch) -> None:
    assert pl._texte_resume({}) == "Aucune nouvelle facture"
    texte = pl._texte_resume(
        {"factures": 2, "doublons": 1, "ecartes": 1, "a_verifier": 1, "erreurs": 1}
    )
    assert "2 factures rangées" in texte
    assert "1 doublon ignoré" in texte
    texte_valider = pl._texte_resume({"a_valider": 1, "a_verifier": 2})
    assert "1 facture à valider" in texte_valider
    assert "2 factures à vérifier" in texte_valider

    class Bilan:
        archives = ["a", "b"]
        doublons = []
        ecartes = []
        a_verifier = []
        erreurs = []

    monkeypatch.setattr(pl.sys, "platform", "darwin")
    appels: list[list[str]] = []
    monkeypatch.setattr(pl.subprocess, "run", lambda args, **_k: appels.append(args))
    pl.notifier_resultat(Bilan())
    assert appels
    monkeypatch.setattr(pl.subprocess, "run", lambda *_a, **_k: (_ for _ in ()).throw(OSError("osascript")))
    pl.notifier_resultat(Bilan())


def test_ecrire_lire_resultat(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setattr(pl, "CONFIG_DIR", tmp_path)
    monkeypatch.setattr(pl, "FICHIER_RESULTAT", tmp_path / "dernier.json")
    assert pl.lire_resultat()["auto_dernier"] == ""
    pl.noter_echec("  panne  ")
    resultat = pl.lire_resultat()
    assert resultat["auto_dernier_erreur"] == "panne"
    assert resultat["auto_dernier_texte"]

    pl.FICHIER_RESULTAT.write_text("[]", encoding="utf-8")
    assert pl.lire_resultat()["auto_dernier"] == ""
    pl.FICHIER_RESULTAT.write_text("{invalide", encoding="utf-8")
    assert pl.lire_resultat()["auto_dernier"] == ""

    pl.FICHIER_RESULTAT.write_text(
        json.dumps({"quand": "pas une date", "factures": 1}), encoding="utf-8"
    )
    resultat = pl.lire_resultat()
    assert resultat["auto_dernier"] == "pas une date"


def test_noter_resultat_et_ecriture_impossible(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setattr(pl, "CONFIG_DIR", tmp_path)
    monkeypatch.setattr(pl, "FICHIER_RESULTAT", tmp_path / "dernier.json")

    class Bilan:
        archives = ["a"]
        doublons = ["b"]
        ecartes = []
        a_verifier = []
        erreurs = []

    pl.noter_resultat(Bilan())
    assert pl.lire_resultat()["auto_dernier"]

    class BilanAvecCopie:
        archives = []
        doublons = []
        ecartes = []
        a_verifier = []
        erreurs = []
        avertissements = ["La copie externe n'a pas pu être créée."]

    pl.noter_resultat(BilanAvecCopie())
    assert "copie externe" in pl.lire_resultat()["auto_dernier_erreur"]

    monkeypatch.setattr(pl.os, "replace", lambda *_a, **_k: (_ for _ in ()).throw(OSError("disque")))
    pl.noter_echec("erreur")


def test_prochaine_fois_et_etat(monkeypatch: pytest.MonkeyPatch) -> None:
    texte = pl._prochaine_fois(18, 0)
    assert " à 18:00" in texte
    assert datetime.strptime(texte.split(" ")[1], "%d/%m/%Y")

    monkeypatch.setattr(pl, "heure", lambda: (10, 30))
    monkeypatch.setattr(pl, "actif", lambda: True)
    monkeypatch.setattr(pl, "disponible", lambda: True)
    monkeypatch.setattr(
        pl,
        "lire_resultat",
        lambda: {"auto_dernier": "x", "auto_dernier_texte": "y", "auto_dernier_erreur": ""},
    )
    etat = pl.etat()
    assert etat["auto_actif"] is True
    assert etat["auto_heure"] == "10:30"
    assert etat["auto_prochain"]
    assert etat["auto_dernier"] == "x"
