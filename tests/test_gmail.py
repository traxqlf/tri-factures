"""Tests isoles de la recuperation Gmail/Orange, sans reseau ni secret."""

from __future__ import annotations

import json
from email.message import EmailMessage, Message
from pathlib import Path

import pytest

from src import gmail_fetcher


# ---------------------------------------------------------------------------
# Helpers de messages
# ---------------------------------------------------------------------------
def _message(
    sujet: str = "Facture 120,00 €",
    corps: str = "Votre facture du mois : 120,00 €",
    *,
    html: str | None = None,
    piece: bytes | None = b"%PDF-1.4 facture",
    nom_piece: str = "facture.pdf",
    message_id: str = "<m1@example.com>",
) -> bytes:
    message = EmailMessage()
    message["Subject"] = sujet
    message["From"] = "Fournisseur <fournisseur@example.com>"
    message["To"] = "moi@example.com"
    message["Date"] = "Thu, 05 Nov 2026 10:00:00 +0100"
    message["Message-ID"] = message_id
    if html is not None:
        message.set_content(corps)
        message.add_alternative(html, subtype="html")
    else:
        message.set_content(corps)
    if piece is not None:
        message.add_attachment(
            piece,
            maintype="application",
            subtype="pdf",
            filename=nom_piece,
        )
    return message.as_bytes()


def _message_objet(
    sujet: str, corps: str = "Total : 42,00 €", **kwargs: object
) -> Message:
    return __import__("email").message_from_bytes(
        _message(sujet, corps, piece=None, **kwargs)
    )


class ClientImapFactice:
    """Client IMAP en memoire, avec des reponses programmables."""

    instances: list["ClientImapFactice"] = []

    def __init__(self, hote: str, port: int, **kwargs: object) -> None:
        self.hote = hote
        self.port = port
        self.kwargs = kwargs
        self.login_appele: tuple[str, str] | None = None
        self.select_appele: list[str] = []
        self.fetch_appeles: list[tuple[bytes, str]] = []
        self.messages: dict[bytes, bytes] = {}
        self.entetes: dict[bytes, bytes] = {}
        self.recherche: ValueError | None = None
        self.erreur_fetch = False
        self.erreur_list = False
        self.erreur_select = False
        self.erreur_login: Exception | None = None
        self.close_erreur = False
        self.logout_erreur = False
        ClientImapFactice.instances.append(self)

    def login(self, adresse: str, mot_de_passe: str) -> tuple[str, list[bytes]]:
        if self.erreur_login is not None:
            raise self.erreur_login
        self.login_appele = (adresse, mot_de_passe)
        return "OK", [b"logged"]

    def list(self) -> tuple[str, list[bytes]]:
        if self.erreur_list:
            raise gmail_fetcher.imaplib.IMAP4.error("list")
        return "OK", [
            b'(\\HasNoChildren) "/" "\\All"',
            b'(\\HasNoChildren) "/" "INBOX"',
        ]

    def select(self, nom: str, readonly: bool = False) -> tuple[str, list[bytes]]:
        if self.erreur_select:
            raise gmail_fetcher.imaplib.IMAP4.error("select")
        self.select_appele.append(nom)
        assert readonly is True
        return "OK", [b"1"]

    def search(self, charset: str | None, *criteres: str) -> tuple[str, list[bytes]]:
        if self.recherche is not None and any(
            "X-GM-RAW" in critere for critere in criteres
        ):
            raise self.recherche
        if any("X-GM-RAW" in critere for critere in criteres):
            return "OK", [b"1 2"]
        return "OK", [b"1 2"]

    def fetch(self, uid: bytes, specification: str) -> tuple[str, list[object]]:
        self.fetch_appeles.append((uid, specification))
        if self.erreur_fetch:
            raise gmail_fetcher.imaplib.IMAP4.error("fetch")
        if b"," in uid:
            reponse: list[object] = []
            for numero in uid.split(b","):
                if "HEADER.FIELDS" in specification:
                    entete = self.entetes.get(
                        numero, b"Message-ID: <m1@example.com>\r\n"
                    )
                    reponse.append(
                        (
                            numero
                            + b" (UID "
                            + numero
                            + b" BODY[HEADER.FIELDS (MESSAGE-ID)] {0}",
                            entete,
                        )
                    )
                else:
                    reponse.append(
                        (numero + b" (RFC822 {0}", self.messages.get(numero, b""))
                    )
                reponse.append(b")")
            return "OK", reponse
        if "HEADER.FIELDS" in specification:
            return "OK", [(b"", self.entetes.get(uid, b"Message-ID: <m1@example.com>\r\n"))]
        contenu = self.messages.get(uid, b"")
        return "OK", [(b"", contenu)]

    def uid(self, command: str, *args: object) -> tuple[str, list[object]]:
        command = command.lower()
        if command == "search":
            return self.search(None, *[str(arg) for arg in args])
        if command == "fetch":
            uid = args[0]
            assert isinstance(uid, (bytes, str))
            return self.fetch(
                uid.encode() if isinstance(uid, str) else uid, str(args[1])
            )
        return "NOK", []

    def close(self) -> None:
        if self.close_erreur:
            raise OSError("close")

    def logout(self) -> None:
        if self.logout_erreur:
            raise OSError("logout")


def _installer_client(monkeypatch: pytest.MonkeyPatch) -> None:
    ClientImapFactice.instances.clear()
    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", ClientImapFactice)
    monkeypatch.setattr(
        gmail_fetcher.ssl, "create_default_context", lambda: object()
    )


# ---------------------------------------------------------------------------
# Domaine, serveur et configuration
# ---------------------------------------------------------------------------
def test_domaine_serveur_et_nom_boite() -> None:
    assert gmail_fetcher.domaine(" Moi@Gmail.COM ") == "gmail.com"
    assert gmail_fetcher.domaine("invalide") == ""
    assert gmail_fetcher.serveur_imap("moi@gmail.com") == ("imap.gmail.com", 993)
    assert gmail_fetcher.serveur_imap("moi@wanadoo.fr") == ("imap.orange.fr", 993)
    assert gmail_fetcher.serveur_imap("moi@free.fr") is None
    assert gmail_fetcher.est_gmail("moi@googlemail.com") is True
    assert gmail_fetcher.est_gmail("moi@orange.fr") is False
    assert gmail_fetcher.nom_boite("moi@gmail.com") == "Gmail"
    assert gmail_fetcher.nom_boite("moi@orange.fr") == "Orange"
    assert gmail_fetcher.nom_boite("moi@free.fr") == ""


def test_est_configure(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(gmail_fetcher, "get_gmail_identifiants", lambda: ("a@b.fr", "x"))
    assert gmail_fetcher.est_configure() is True
    monkeypatch.setattr(gmail_fetcher, "get_gmail_identifiants", lambda: ("", "x"))
    assert gmail_fetcher.est_configure() is False


# ---------------------------------------------------------------------------
# Memoire des messages vus
# ---------------------------------------------------------------------------
def test_vus_charger_ajouter_enregistrer(tmp_path: Path) -> None:
    fichier = tmp_path / "gmail_vus.json"
    vus = gmail_fetcher._Vus(chemin=fichier).charger()
    assert vus.identifiants == set()
    vus.ajouter("<a>")
    assert "<a>" in vus
    vus.enregistrer()
    assert json.loads(fichier.read_text(encoding="utf-8")) == ["<a>"]
    assert gmail_fetcher._Vus(chemin=fichier).charger().identifiants == {"<a>"}

    fichier.write_text("{invalide", encoding="utf-8")
    assert gmail_fetcher._Vus(chemin=fichier).charger().identifiants == set()

    vus_long = gmail_fetcher._Vus(chemin=fichier)
    vus_long.identifiants = {str(index) for index in range(5005)}
    vus_long.enregistrer()
    assert len(json.loads(fichier.read_text(encoding="utf-8"))) == 5000


# ---------------------------------------------------------------------------
# Connexion de verification
# ---------------------------------------------------------------------------
def test_verifier_connexion_validation() -> None:
    assert gmail_fetcher.verifier_connexion("", "")[0] is False
    assert gmail_fetcher.verifier_connexion("sans-arobase", "x")[0] is False
    assert gmail_fetcher.verifier_connexion("moi@free.fr", "x")[0] is False


def test_verifier_connexion_gmail_succes(monkeypatch: pytest.MonkeyPatch) -> None:
    _installer_client(monkeypatch)
    ok, message = gmail_fetcher.verifier_connexion("moi@gmail.com", "abcd efgh ijkl mnop")
    assert ok is True
    assert "Gmail" in message
    client = ClientImapFactice.instances[0]
    assert client.login_appele == ("moi@gmail.com", "abcdefghijklmnop")
    assert client.select_appele == ["INBOX"]


def test_verifier_connexion_erreurs(monkeypatch: pytest.MonkeyPatch) -> None:
    _installer_client(monkeypatch)
    client = ClientImapFactice("imap.gmail.com", 993)
    client.erreur_login = gmail_fetcher.imaplib.IMAP4.error("refus")
    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", lambda *_a, **_k: client)
    ok, message = gmail_fetcher.verifier_connexion("moi@gmail.com", "x")
    assert ok is False
    assert "mot de passe d'application" in message

    client2 = ClientImapFactice("imap.orange.fr", 993)
    client2.erreur_login = OSError("reseau")
    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", lambda *_a, **_k: client2)
    monkeypatch.setattr(gmail_fetcher.time, "sleep", lambda _duree: None)
    ok, message = gmail_fetcher.verifier_connexion("moi@orange.fr", "x")
    assert ok is False
    assert "Internet" in message
    assert "3 tentatives" in message

    client3 = ClientImapFactice("imap.orange.fr", 993)
    client3.erreur_login = gmail_fetcher.imaplib.IMAP4.error("refus")
    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", lambda *_a, **_k: client3)
    ok, message = gmail_fetcher.verifier_connexion("moi@orange.fr", "x")
    assert ok is False
    assert "Orange" in message


# ---------------------------------------------------------------------------
# Decodage, noms de fichiers et pieces jointes
# ---------------------------------------------------------------------------
def test_decoder_et_nom_fichier() -> None:
    assert gmail_fetcher._decoder(None) == ""
    assert gmail_fetcher._decoder("Facture") == "Facture"
    encode = "=?utf-8?b?Q2Fmw6k=?="
    assert "Caf" in gmail_fetcher._decoder(encode)

    assert gmail_fetcher._nom_fichier_sur("../../facture.pdf") == "facture.pdf"
    assert gmail_fetcher._nom_fichier_sur("ma facture 2026.pdf") == "ma_facture_2026.pdf"
    assert gmail_fetcher._nom_fichier_sur("...") == "piece_jointe.pdf"
    long = "a" * 200 + ".pdf"
    nom = gmail_fetcher._nom_fichier_sur(long)
    assert len(nom) <= gmail_fetcher.LONGUEUR_NOM_FICHIER
    assert nom.endswith(".pdf")


def test_identifiant_message(monkeypatch: pytest.MonkeyPatch) -> None:
    client = ClientImapFactice("h", 1)
    assert gmail_fetcher._identifiant_message(client, b"1") == "<m1@example.com>"

    client.erreur_fetch = True
    assert gmail_fetcher._identifiant_message(client, b"1") == ""
    client.erreur_fetch = False
    client.fetch = lambda *_a, **_k: ("OK", [b"pas un tuple"])  # type: ignore[method-assign]
    assert gmail_fetcher._identifiant_message(client, b"1") == ""
    client.fetch = lambda *_a, **_k: ("NOK", [])  # type: ignore[method-assign]
    assert gmail_fetcher._identifiant_message(client, b"1") == ""


def test_identifiants_messages_par_lot() -> None:
    client = ClientImapFactice("h", 1)
    client.entetes[b"1"] = b"Message-ID: <a@example.com>\r\n"
    client.entetes[b"2"] = b"Message-ID: <b@example.com>\r\n"
    identifiants = gmail_fetcher._identifiants_messages(client, [b"1", b"2"])
    assert identifiants == {b"1": "<a@example.com>", b"2": "<b@example.com>"}
    assert len(client.fetch_appeles) == 1
    assert client.fetch_appeles[0][0] == b"1,2"


def test_identifiants_messages_plus_de_100_par_lots() -> None:
    client = ClientImapFactice("h", 1)
    uids = [str(numero).encode() for numero in range(1, 121)]
    for uid in uids:
        client.entetes[uid] = f"Message-ID: <{uid.decode()}@example.com>\r\n".encode()
    identifiants = gmail_fetcher._identifiants_messages(client, uids)
    assert len(identifiants) == 120
    assert identifiants[b"1"] == "<1@example.com>"
    assert identifiants[b"120"] == "<120@example.com>"
    assert len(client.fetch_appeles) == 2
    assert client.fetch_appeles[0][0] == b",".join(uids[:100])
    assert client.fetch_appeles[1][0] == b",".join(uids[100:])


def test_pieces_jointes_pdf() -> None:
    message = __import__("email").message_from_bytes(
        _message(piece=b"%PDF-1.4 contenu", nom_piece="Facture 2026.pdf")
    )
    pieces = gmail_fetcher._pieces_jointes_pdf(message)
    assert pieces == [("Facture_2026.pdf", b"%PDF-1.4 contenu")]

    sans_pdf = __import__("email").message_from_bytes(
        _message(piece=b"pas pdf", nom_piece="note.txt")
    )
    assert gmail_fetcher._pieces_jointes_pdf(sans_pdf) == []

    trop_gros = __import__("email").message_from_bytes(_message(piece=b"%PDF" + b"x" * 30))
    monkeypatch = pytest.MonkeyPatch()
    monkeypatch.setattr(gmail_fetcher, "TAILLE_MAX_OCTETS", 10)
    try:
        assert gmail_fetcher._pieces_jointes_pdf(trop_gros) == []
    finally:
        monkeypatch.undo()


# ---------------------------------------------------------------------------
# Corps de message et filtres
# ---------------------------------------------------------------------------
def test_html_et_corps() -> None:
    assert gmail_fetcher._nettoyer_lignes("  a  \n\n b\t c ") == "a\nb c"
    html = "<html><head><style>x</style></head><body><p>Facture</p><table><tr><td>120,00 €</td></tr></table></body></html>"
    texte = gmail_fetcher._html_en_texte(html)
    assert "Facture" in texte
    assert "120,00" in texte
    assert "x" not in texte.split("Facture")[0]

    message = __import__("email").message_from_bytes(
        _message(html="<p>Facture <b>120,00 €</b></p>", corps="version texte")
    )
    corps = gmail_fetcher._corps_du_mail(message)
    assert "120,00" in corps
    assert "Facture" in corps


def test_filtres_facture_et_montants() -> None:
    assert gmail_fetcher._evoque_une_facture("Votre facture") is True
    assert gmail_fetcher._evoque_une_facture("publicite") is False
    assert gmail_fetcher._objet_annonce_une_facture("FACTURE novembre") is True
    assert gmail_fetcher._objet_annonce_une_facture("votre releve") is False
    assert gmail_fetcher._montants_du_texte("Total 39,90 € puis 12.00 EUR") == [39.9, 12.0]
    assert gmail_fetcher._contient_un_montant("0,00 €") is False
    assert gmail_fetcher._contient_un_montant("12,50 €") is True
    message = __import__("email").message_from_bytes(_message())
    assert gmail_fetcher._ressemble_a_une_facture(message) is True


# ---------------------------------------------------------------------------
# PDF reconstitue
# ---------------------------------------------------------------------------
def test_couper_echapper_et_pdf() -> None:
    assert gmail_fetcher._couper_lignes("court") == ["court"]
    coupees = gmail_fetcher._couper_lignes("mot " * 40, 20)
    assert len(coupees) > 1
    assert all(len(ligne) <= 20 for ligne in coupees)
    assert gmail_fetcher._couper_lignes("A" * 30, 20)[0] == "A" * 20
    assert gmail_fetcher._echapper_pdf("a(b)\\c") == "a\\(b\\)\\\\c"
    pdf = gmail_fetcher._pdf_depuis_lignes([("Facture", True), ("Total 120,00 €", False)])
    assert pdf.startswith(b"%PDF-1.4")
    assert b"Helvetica" in pdf
    long_pdf = gmail_fetcher._pdf_depuis_lignes(
        [(f"Ligne {index}", False) for index in range(100)]
    )
    assert long_pdf.count(b"/Type /Page") >= 1


def test_facture_sans_pdf() -> None:
    message = _message_objet("Facture 120,00 €", "Total : 120,00 €")
    resultat = gmail_fetcher._facture_sans_pdf(message)
    assert resultat is not None
    nom, contenu = resultat
    assert nom.endswith(".pdf")
    assert contenu.startswith(b"%PDF")

    assert gmail_fetcher._facture_sans_pdf(_message_objet("Publicite")) is None
    assert gmail_fetcher._facture_sans_pdf(_message_objet("Facture 0,00 €")) is None
    assert (
        gmail_fetcher._facture_sans_pdf(
            _message_objet("Facture disponible", "Consultez votre espace client.")
        )
        is None
    )


# ---------------------------------------------------------------------------
# Dossiers, recherche et recuperation
# ---------------------------------------------------------------------------
def test_dossier_et_ouverture() -> None:
    client = ClientImapFactice("h", 993)
    dossier = gmail_fetcher._dossier_toute_la_boite(client)
    assert dossier is not None
    assert "All" in dossier

    client.erreur_list = True
    assert gmail_fetcher._dossier_toute_la_boite(client) is None
    client.erreur_list = False
    client.list = lambda: ("NOK", [])  # type: ignore[method-assign]
    assert gmail_fetcher._dossier_toute_la_boite(client) is None

    client.list = lambda: ("OK", [b"pas un dossier"])  # type: ignore[method-assign]
    assert gmail_fetcher._dossier_toute_la_boite(client) is None

    client.list = lambda: ("OK", [b'(\\HasNoChildren) "/" "INBOX"'])  # type: ignore[method-assign]
    gmail_fetcher._ouvrir_boite(client, gmail=False)
    assert client.select_appele[-1] == "INBOX"
    client.erreur_select = True
    with pytest.raises(gmail_fetcher.imaplib.IMAP4.error):
        gmail_fetcher._ouvrir_boite(client)


def test_date_imap_et_recherche() -> None:
    assert gmail_fetcher._date_imap("") == ""
    assert gmail_fetcher._date_imap("2023-09-01") == "01-Sep-2023"

    client = ClientImapFactice("h", 993)
    identifiants, tri = gmail_fetcher._chercher_mails(client, "2023-09", gmail=True)
    assert tri is True
    assert identifiants == [b"1", b"2"]

    client2 = ClientImapFactice("h", 993)
    client2.recherche = gmail_fetcher.imaplib.IMAP4.error("non supporte")
    identifiants, tri = gmail_fetcher._chercher_mails(client2, "", gmail=True)
    assert tri is False
    assert identifiants == [b"1", b"2"]

    client3 = ClientImapFactice("h", 993)
    client3.search = lambda *_a, **_k: ("NOK", [b""])  # type: ignore[method-assign]
    with pytest.raises(gmail_fetcher.imaplib.IMAP4.error):
        gmail_fetcher._chercher_mails(client3, "", gmail=False)


def test_recuperer_factures_sans_configuration(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(gmail_fetcher, "est_configure", lambda: False)
    destination = tmp_path / "entree"
    assert gmail_fetcher.recuperer_factures(destination) == []
    assert destination.is_dir()


def test_recuperer_factures_domaine_inconnu(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(gmail_fetcher, "est_configure", lambda: True)
    monkeypatch.setattr(
        gmail_fetcher, "get_gmail_identifiants", lambda: ("moi@free.fr", "secret")
    )
    assert gmail_fetcher.recuperer_factures(tmp_path) == []


def test_recuperer_factures_avec_piece_jointe(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _installer_client(monkeypatch)
    monkeypatch.setattr(gmail_fetcher, "est_configure", lambda: True)
    monkeypatch.setattr(
        gmail_fetcher, "get_gmail_identifiants", lambda: ("moi@gmail.com", "secret")
    )
    vus = gmail_fetcher._Vus(chemin=tmp_path / "vus.json")
    monkeypatch.setattr(gmail_fetcher, "_Vus", lambda *_args, **_kwargs: vus)

    client = ClientImapFactice.instances[0] if ClientImapFactice.instances else None

    def fabriquer(*_args: object, **_kwargs: object) -> ClientImapFactice:
        nouveau = ClientImapFactice("imap.gmail.com", 993)
        nouveau.messages[b"1"] = _message()
        ClientImapFactice.instances.append(nouveau)
        return nouveau

    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", fabriquer)
    ecrits = gmail_fetcher.recuperer_factures(tmp_path, limite=10)
    assert len(ecrits) == 1
    assert ecrits[0].read_bytes().startswith(b"%PDF")
    assert "<m1@example.com>" in vus.identifiants
    assert client is None or True


def test_recuperer_factures_reconstitue_et_ignore(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _installer_client(monkeypatch)
    monkeypatch.setattr(gmail_fetcher, "est_configure", lambda: True)
    monkeypatch.setattr(
        gmail_fetcher, "get_gmail_identifiants", lambda: ("moi@orange.fr", "secret")
    )
    vus = gmail_fetcher._Vus(chemin=tmp_path / "vus.json")
    monkeypatch.setattr(gmail_fetcher, "_Vus", lambda *_args, **_kwargs: vus)

    def fabriquer(*_args: object, **_kwargs: object) -> ClientImapFactice:
        client = ClientImapFactice("imap.orange.fr", 993)
        client.messages[b"1"] = _message(piece=None, sujet="Facture 120,00 €")
        client.messages[b"2"] = _message(piece=None, sujet="Publicite")
        return client

    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", fabriquer)
    ecrits = gmail_fetcher.recuperer_factures(tmp_path, limite=10)
    assert len(ecrits) == 1
    assert ecrits[0].read_bytes().startswith(b"%PDF")


def test_recuperer_factures_deja_vu_et_limite(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _installer_client(monkeypatch)
    monkeypatch.setattr(gmail_fetcher, "est_configure", lambda: True)
    monkeypatch.setattr(
        gmail_fetcher, "get_gmail_identifiants", lambda: ("moi@gmail.com", "secret")
    )
    vus = gmail_fetcher._Vus(chemin=tmp_path / "vus.json")
    vus.identifiants = {"<m1@example.com>"}
    vus.enregistrer()
    monkeypatch.setattr(gmail_fetcher, "_Vus", lambda *_args, **_kwargs: vus)

    def fabriquer(*_args: object, **_kwargs: object) -> ClientImapFactice:
        client = ClientImapFactice("imap.gmail.com", 993)
        client.messages[b"1"] = _message()
        return client

    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", fabriquer)
    assert gmail_fetcher.recuperer_factures(tmp_path, limite=10) == []
    assert gmail_fetcher.recuperer_factures(tmp_path, limite=0) == []


def test_recuperer_factures_echec_ecriture_non_marque_comme_vu(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _installer_client(monkeypatch)
    monkeypatch.setattr(gmail_fetcher, "est_configure", lambda: True)
    monkeypatch.setattr(
        gmail_fetcher, "get_gmail_identifiants", lambda: ("moi@gmail.com", "secret")
    )
    vus = gmail_fetcher._Vus(chemin=tmp_path / "vus.json")
    monkeypatch.setattr(gmail_fetcher, "_Vus", lambda *_args, **_kwargs: vus)

    def fabriquer(*_args: object, **_kwargs: object) -> ClientImapFactice:
        client = ClientImapFactice("imap.gmail.com", 993)
        client.messages[b"1"] = _message()
        client.search = lambda *_a, **_k: ("OK", [b"1"])  # type: ignore[method-assign]
        return client

    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", fabriquer)
    vrai_chemin_libre = gmail_fetcher._chemin_libre

    def echouer(*_args: object, **_kwargs: object) -> Path:
        raise OSError("disque plein")

    monkeypatch.setattr(gmail_fetcher, "_chemin_libre", echouer)
    assert gmail_fetcher.recuperer_factures(tmp_path, limite=10) == []
    assert "<m1@example.com>" not in vus.identifiants
    assert list(tmp_path.glob("*.pdf")) == []

    monkeypatch.setattr(gmail_fetcher, "_chemin_libre", vrai_chemin_libre)
    ecrits = gmail_fetcher.recuperer_factures(tmp_path, limite=10)
    assert len(ecrits) == 1
    assert ecrits[0].read_bytes().startswith(b"%PDF")
    assert "<m1@example.com>" in vus.identifiants


def test_recuperer_factures_erreur_imap(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _installer_client(monkeypatch)
    monkeypatch.setattr(gmail_fetcher, "est_configure", lambda: True)
    monkeypatch.setattr(
        gmail_fetcher, "get_gmail_identifiants", lambda: ("moi@gmail.com", "secret")
    )
    vus = gmail_fetcher._Vus(chemin=tmp_path / "vus.json")
    monkeypatch.setattr(gmail_fetcher, "_Vus", lambda *_args, **_kwargs: vus)

    def fabriquer(*_args: object, **_kwargs: object) -> ClientImapFactice:
        client = ClientImapFactice("imap.gmail.com", 993)
        client.erreur_login = gmail_fetcher.imaplib.IMAP4.error("refus")
        return client

    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", fabriquer)
    with pytest.raises(gmail_fetcher.ErreurGmail, match="refusé"):
        gmail_fetcher.recuperer_factures(tmp_path)
