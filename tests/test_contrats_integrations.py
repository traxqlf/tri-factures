"""Tests de contrat des intégrations Gmail, Gemini et Outlook.

Ces tests figent ce que chaque fournisseur reçoit réellement : adresse,
en-têtes, corps de requête, lecture seule et délai maximal. Aucun réseau réel
n'est utilisé : les réponses sont locales et programmées.
"""

from __future__ import annotations

import io
import sys
import types
import urllib.error
import urllib.parse
from email.message import EmailMessage
from pathlib import Path

import pytest

from src import extractor, gmail_fetcher
from src import outlook_fetcher as of
from src.extractor import FactureExtraite


# ---------------------------------------------------------------------------
# Gmail : contrat IMAP et reprise sur incident passager
# ---------------------------------------------------------------------------
class ContratImap:
    """Serveur IMAP factice qui note chaque commande reçue."""

    instances: list["ContratImap"] = []
    echecs_ouverture = 0

    def __init__(self, hote: str, port: int, **kwargs: object) -> None:
        ContratImap.instances.append(self)
        if ContratImap.echecs_ouverture:
            ContratImap.echecs_ouverture -= 1
            raise TimeoutError("délai IMAP dépassé")
        self.hote = hote
        self.port = port
        self.kwargs = kwargs
        self.commandes: list[tuple[object, ...]] = []
        self.messages = {b"1": _message_contrat()}
        self.entetes = {b"1": b"Message-ID: <contrat@example.com>\r\n"}
        self.recherches = 0

    def login(self, adresse: str, mot_de_passe: str) -> tuple[str, list[bytes]]:
        self.commandes.append(("login", adresse, mot_de_passe))
        return "OK", [b"ok"]

    def list(self) -> tuple[str, list[bytes]]:
        self.commandes.append(("list",))
        return "OK", [
            b'(\\HasNoChildren) "/" "\\All"',
            b'(\\HasNoChildren) "/" "INBOX"',
        ]

    def select(self, nom: str, readonly: bool = False) -> tuple[str, list[bytes]]:
        self.commandes.append(("select", nom, readonly))
        return "OK", [b"1"]

    def search(self, charset: str | None, *criteres: str) -> tuple[str, list[bytes]]:
        self.commandes.append(("search", charset, *criteres))
        self.recherches += 1
        # La première passe Gmail trouve le mail, la seconde n'ajoute rien.
        return ("OK", [b"1"]) if self.recherches == 1 else ("OK", [b""])

    def fetch(self, uid: bytes, specification: str) -> tuple[str, list[object]]:
        self.commandes.append(("fetch", uid, specification))
        if "HEADER.FIELDS" in specification:
            return "OK", [(b"", self.entetes[uid])]
        return "OK", [(b"", self.messages[uid])]

    def uid(self, command: str, *args: object) -> tuple[str, list[object]]:
        self.commandes.append(("uid", command, *args))
        if command.lower() == "search":
            return self.search(None, *[str(arg) for arg in args])
        if command.lower() == "fetch":
            uid = args[0]
            assert isinstance(uid, (bytes, str))
            return self.fetch(
                uid.encode() if isinstance(uid, str) else uid, str(args[1])
            )
        return "NOK", []

    def logout(self) -> None:
        self.commandes.append(("logout",))


def _message_contrat() -> bytes:
    message = EmailMessage()
    message["Subject"] = "Facture 120,00 €"
    message["From"] = "Fournisseur <fournisseur@example.com>"
    message["Date"] = "Thu, 05 Nov 2026 10:00:00 +0100"
    message["Message-ID"] = "<contrat@example.com>"
    message.set_content("Votre facture du mois : 120,00 €")
    message.add_attachment(
        b"%PDF-1.4 facture de contrat",
        maintype="application",
        subtype="pdf",
        filename="facture.pdf",
    )
    return message.as_bytes()


def _installer_imap(monkeypatch: pytest.MonkeyPatch) -> None:
    ContratImap.instances.clear()
    ContratImap.echecs_ouverture = 0
    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", ContratImap)
    monkeypatch.setattr(gmail_fetcher.ssl, "create_default_context", lambda: "contexte-ssl")
    monkeypatch.setattr(gmail_fetcher.time, "sleep", lambda _duree: None)


def test_contrat_gmail_connexion_et_lecture_seule(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    _installer_imap(monkeypatch)
    monkeypatch.setattr(gmail_fetcher, "est_configure", lambda: True)
    monkeypatch.setattr(
        gmail_fetcher, "get_gmail_identifiants", lambda: ("moi@gmail.com", "abcd efgh ijkl mnop")
    )
    vus = gmail_fetcher._Vus(chemin=tmp_path / "vus.json")
    monkeypatch.setattr(gmail_fetcher, "_Vus", lambda *_args, **_kwargs: vus)

    fichiers = gmail_fetcher.recuperer_factures(tmp_path / "entree", limite=10)

    assert [f.name for f in fichiers] == ["facture.pdf"]
    assert fichiers[0].read_bytes().startswith(b"%PDF")
    client = ContratImap.instances[0]
    assert client.hote == "imap.gmail.com"
    assert client.port == 993
    assert client.kwargs["timeout"] == gmail_fetcher.DELAI_IMAP_SECONDES
    assert client.kwargs["ssl_context"] == "contexte-ssl"
    assert ("login", "moi@gmail.com", "abcdefghijklmnop") in client.commandes
    assert any(
        commande[0] == "select" and commande[2] is True
        for commande in client.commandes
    )
    # Aucune commande d'écriture : la boîte reste intacte.
    assert not any(
        commande[0] in {"store", "copy", "expunge", "append", "delete"}
        for commande in client.commandes
    )
    assert any(
        commande[0] == "fetch" and "RFC822" in str(commande[2])
        for commande in client.commandes
    )


def test_contrat_gmail_reessaye_une_coupure_passagere(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _installer_imap(monkeypatch)
    ContratImap.echecs_ouverture = 2
    pauses: list[float] = []
    monkeypatch.setattr(gmail_fetcher.time, "sleep", pauses.append)
    monkeypatch.setattr(gmail_fetcher, "est_configure", lambda: True)
    monkeypatch.setattr(
        gmail_fetcher, "get_gmail_identifiants", lambda: ("moi@gmail.com", "secret")
    )

    ok, message = gmail_fetcher.verifier_connexion("moi@gmail.com", "secret")

    assert ok is True
    assert "connectée" in message
    assert len(ContratImap.instances) == 3
    assert pauses == [0.5, 1.0]


def test_contrat_gmail_ne_reessaye_pas_un_mot_de_passe_refuse(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _installer_imap(monkeypatch)

    class Refus(ContratImap):
        def login(self, adresse: str, mot_de_passe: str) -> tuple[str, list[bytes]]:
            self.commandes.append(("login", adresse, mot_de_passe))
            raise gmail_fetcher.imaplib.IMAP4.error("authentication failed")

    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", Refus)
    ok, message = gmail_fetcher.verifier_connexion("moi@gmail.com", "secret")

    assert ok is False
    assert "Gmail a refusé" in message
    assert len(ContratImap.instances) == 1


# ---------------------------------------------------------------------------
# Gemini : contrat du SDK et reprise sur surcharge
# ---------------------------------------------------------------------------
def _facture_contrat() -> FactureExtraite:
    return FactureExtraite(
        fournisseur_brut="ACME SARL",
        numero_facture="F-001",
        date_facture="2026-01-15",
        montant_ht=100.0,
        montant_tva_total=20.0,
        montant_ttc=120.0,
        est_un_avoir=False,
    )


def _installer_gemini(
    monkeypatch: pytest.MonkeyPatch, appels: list[dict[str, object]], erreurs: list[Exception]
) -> None:
    def HttpOptions(**kwargs: object) -> dict[str, object]:
        appels.append({"http_options": kwargs})
        return kwargs

    class Part:
        @staticmethod
        def from_bytes(**kwargs: object) -> object:
            appels.append({"part": kwargs})
            return "part-pdf"

    class Config:
        def __init__(self, **kwargs: object) -> None:
            appels.append({"config": kwargs})

    class ThinkingConfig:
        def __init__(self, **kwargs: object) -> None:
            appels.append({"thinking": kwargs})

    class Modeles:
        def list(self) -> list[object]:
            return []

        def generate_content(self, **kwargs: object) -> object:
            appels.append({"generate": kwargs})
            if erreurs:
                raise erreurs.pop(0)
            return types.SimpleNamespace(parsed=_facture_contrat())

    class Client:
        def __init__(self, api_key: str, http_options: object = None) -> None:
            appels.append({"client": {"api_key": api_key, "http_options": http_options}})
            self.models = Modeles()

    faux_types = types.ModuleType("google.genai")
    faux_types.types = faux_types  # type: ignore[attr-defined]
    faux_types.Client = Client  # type: ignore[attr-defined]
    faux_types.HttpOptions = HttpOptions  # type: ignore[attr-defined]
    faux_types.Part = Part  # type: ignore[attr-defined]
    faux_types.GenerateContentConfig = Config  # type: ignore[attr-defined]
    faux_types.ThinkingConfig = ThinkingConfig  # type: ignore[attr-defined]
    faux_google = types.ModuleType("google")
    faux_google.genai = faux_types  # type: ignore[attr-defined]
    monkeypatch.setitem(sys.modules, "google", faux_google)
    monkeypatch.setitem(sys.modules, "google.genai", faux_types)
    monkeypatch.setattr(extractor, "charger_env", lambda: None)
    monkeypatch.setattr(extractor, "get_gemini_model", lambda: "gemini-3.5-flash")
    monkeypatch.setattr(extractor, "_modeles_vus", [])
    monkeypatch.setattr(extractor, "_modeles_inexistants", set())
    monkeypatch.setattr(extractor, "_correspondance_modeles", {})
    monkeypatch.setattr(extractor, "_sans_thinking", True)
    monkeypatch.setattr(extractor, "_respecter_pause", lambda: None)


def test_contrat_gemini_envoie_le_pdf_et_le_schema(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    pdf = tmp_path / "facture.pdf"
    pdf.write_bytes(b"%PDF-1.4 contrat")
    appels: list[dict[str, object]] = []
    _installer_gemini(monkeypatch, appels, [])

    resultat = extractor.extraire_avec_gemini(
        pdf, model="gemini-3.5-flash", cle_api="cle-de-test"
    )

    assert resultat is not None
    assert resultat.numero_facture == "F-001"
    client = next(appel["client"] for appel in appels if "client" in appel)
    assert client["api_key"] == "cle-de-test"
    assert client["http_options"] == {
        "timeout": extractor.DELAI_GEMINI_SECONDES * 1000
    }
    generate = next(appel["generate"] for appel in appels if "generate" in appel)
    assert generate["model"] == "gemini-3.5-flash"
    assert "part-pdf" in generate["contents"]
    part = next(appel["part"] for appel in appels if "part" in appel)
    assert part == {"data": b"%PDF-1.4 contrat", "mime_type": "application/pdf"}
    config = next(appel["config"] for appel in appels if "config" in appel)
    assert config["response_mime_type"] == "application/json"
    assert config["response_schema"] is FactureExtraite
    assert config["temperature"] == 0.0


def test_contrat_gemini_reessaye_apres_surcharge(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    pdf = tmp_path / "facture.pdf"
    pdf.write_bytes(b"%PDF-1.4 contrat")
    appels: list[dict[str, object]] = []
    pauses: list[float] = []
    _installer_gemini(
        monkeypatch,
        appels,
        [RuntimeError("503 unavailable"), RuntimeError("429 quota")],
    )
    monkeypatch.setattr(extractor.time, "sleep", pauses.append)

    resultat = extractor.extraire_avec_gemini(
        pdf, model="gemini-3.5-flash", cle_api="cle-de-test"
    )

    assert resultat is not None
    assert len([appel for appel in appels if "generate" in appel]) == 3
    assert pauses == [2.0, 4.0]


# ---------------------------------------------------------------------------
# Outlook : contrat HTTP Microsoft Graph
# ---------------------------------------------------------------------------
class ReponseContrat:
    def __init__(self, contenu: bytes = b"{}") -> None:
        self.contenu = contenu

    def read(self, _taille: int | None = None) -> bytes:
        return self.contenu

    def __enter__(self) -> "ReponseContrat":
        return self

    def __exit__(self, *_args: object) -> None:
        return None


def _http_erreur(code: int) -> urllib.error.HTTPError:
    return urllib.error.HTTPError(
        "https://graph.microsoft.com/v1.0/me",
        code,
        "erreur",
        {},
        io.BytesIO(b'{"error":"surcharge"}'),
    )


def test_contrat_outlook_requete_json(monkeypatch: pytest.MonkeyPatch) -> None:
    requetes: list[object] = []

    def urlopen(requete: object, timeout: float) -> ReponseContrat:
        requetes.append((requete, timeout))
        return ReponseContrat(b'{"id":"boite-1"}')

    monkeypatch.setattr(of.urllib.request, "urlopen", urlopen)
    resultat = of._requete_json(
        "https://graph.microsoft.com/v1.0/me",
        methode="POST",
        donnees={"client_id": "client", "scope": "Mail.Read"},
        jeton="jeton-test",
    )

    assert resultat == {"id": "boite-1"}
    requete, timeout = requetes[0]
    assert requete.full_url == "https://graph.microsoft.com/v1.0/me"
    assert requete.get_method() == "POST"
    assert requete.get_header("Authorization") == "Bearer jeton-test"
    assert requete.get_header("Content-type") == "application/x-www-form-urlencoded"
    assert urllib.parse.parse_qs(requete.data.decode("ascii")) == {
        "client_id": ["client"],
        "scope": ["Mail.Read"],
    }
    assert timeout == of.DELAI_RESEAU


def test_contrat_outlook_telechargement(monkeypatch: pytest.MonkeyPatch) -> None:
    requetes: list[object] = []

    def urlopen(requete: object, timeout: float) -> ReponseContrat:
        requetes.append((requete, timeout))
        return ReponseContrat(b"%PDF-1.4")

    monkeypatch.setattr(of.urllib.request, "urlopen", urlopen)
    contenu = of._telecharger(
        "https://graph.microsoft.com/v1.0/me/messages/m1/attachments/a1/$value",
        "jeton-test",
    )

    assert contenu == b"%PDF-1.4"
    requete, timeout = requetes[0]
    assert requete.get_header("Authorization") == "Bearer jeton-test"
    assert timeout == of.DELAI_RESEAU


def test_contrat_outlook_reessaye_une_surcharge(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    reponses = [_http_erreur(503), _http_erreur(429), ReponseContrat(b'{"ok":true}')]
    appels: list[object] = []
    pauses: list[float] = []

    def urlopen(requete: object, timeout: float) -> ReponseContrat:
        appels.append((requete, timeout))
        reponse = reponses.pop(0)
        if isinstance(reponse, urllib.error.HTTPError):
            raise reponse
        return reponse

    monkeypatch.setattr(of.urllib.request, "urlopen", urlopen)
    monkeypatch.setattr(of.time, "sleep", pauses.append)

    assert of._requete_json("https://graph.microsoft.com/v1.0/me") == {"ok": True}
    assert len(appels) == 3
    assert pauses == [0.5, 1.0]


def test_contrat_outlook_ne_reessaye_pas_un_refus(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    appels: list[object] = []

    def urlopen(requete: object, timeout: float) -> ReponseContrat:
        appels.append((requete, timeout))
        raise _http_erreur(403)

    monkeypatch.setattr(of.urllib.request, "urlopen", urlopen)
    with pytest.raises(RuntimeError, match="refusé"):
        of._requete_json("https://graph.microsoft.com/v1.0/me")
    assert len(appels) == 1


def test_contrat_outlook_epuise_les_tentatives_reseau(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    appels: list[object] = []
    pauses: list[float] = []

    def urlopen(requete: object, timeout: float) -> ReponseContrat:
        appels.append((requete, timeout))
        raise urllib.error.URLError("coupure")

    monkeypatch.setattr(of.urllib.request, "urlopen", urlopen)
    monkeypatch.setattr(of.time, "sleep", pauses.append)

    with pytest.raises(RuntimeError, match="3 tentatives"):
        of._requete_json("https://graph.microsoft.com/v1.0/me")
    assert len(appels) == of.TENTATIVES_RESEAU
    assert pauses == [0.5, 1.0]
