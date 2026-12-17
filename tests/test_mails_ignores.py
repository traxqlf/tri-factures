"""Tests des mails avec un PDF non retenu (stockage, Gmail, Outlook).

Aucun réseau : IMAP et Microsoft Graph sont simulés. Les boîtes restent en
lecture seule et aucun mail n'est marqué comme lu.
"""

from __future__ import annotations

import json
import os
import stat
import urllib.parse
from email.message import EmailMessage
from pathlib import Path

import pytest

from src import gmail_fetcher, mails_ignores
from src import outlook_fetcher as of


# ---------------------------------------------------------------------------
# Stockage local
# ---------------------------------------------------------------------------
def test_mails_ignores_stockage_public_plafond_et_atomicite(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemin = tmp_path / "data" / "gmail_mails_ignores.json"
    entree = {
        "cle": mails_ignores.cle_mail("gmail", "<a@example.com>"),
        "fournisseur": "gmail",
        "message_id": "<a@example.com>",
        "uid": "7",
        "boite": "Gmail",
        "objet": "Votre commande",
        "expediteur": "Boutique <boutique@example.com>",
        "date": "2026-11-06",
        "pieces": ["recu.pdf"],
        "raison": "Mail déjà lu",
    }
    ajoutee = mails_ignores.ajouter(chemin, entree)
    assert ajoutee is not None
    assert ajoutee["detecte"]
    if os.name != "nt":
        assert stat.S_IMODE(chemin.stat().st_mode) == 0o600
    assert entree["cle"] == mails_ignores.cle_mail("gmail", "<a@example.com>")
    assert entree["cle"] != mails_ignores.cle_mail("outlook", "<a@example.com>")

    publiques = mails_ignores.lister_public(chemin)
    assert len(publiques) == 1
    assert set(publiques[0]) == set(mails_ignores.CHAMPS_PUBLICS)
    assert publiques[0]["pieces"] == ["recu.pdf"]
    assert "message_id" not in publiques[0]
    assert "uid" not in publiques[0]
    assert "detecte" not in publiques[0]

    # Un second passage remplace l'entree au lieu de la dupliquer.
    mails_ignores.ajouter(chemin, {**entree, "objet": "Objet corrigé"})
    assert len(mails_ignores.lister(chemin)) == 1
    assert mails_ignores.trouver(chemin, entree["cle"])["objet"] == "Objet corrigé"

    assert mails_ignores.ajouter(chemin, {"cle": "incomplet"}) is None
    assert mails_ignores.trouver(chemin, "inconnue") is None

    # Plafond : seuls les 100 mails les plus recents restent.
    for index in range(120):
        mois = index // 28 + 1
        jour = index % 28 + 1
        mails_ignores.ajouter(
            chemin,
            {
                "cle": f"mail-{index:03d}",
                "fournisseur": "gmail",
                "message_id": f"<{index}@example.com>",
                "boite": "Gmail",
                "date": f"2026-{mois:02d}-{jour:02d}",
                "pieces": ["recu.pdf"],
                "raison": "Test",
            },
        )
    restantes = mails_ignores.lister(chemin)
    assert len(restantes) == mails_ignores.MAX_ENTREES
    assert restantes[0]["date"] == "2026-11-06"
    assert restantes[1]["date"] == "2026-05-08"
    assert all(item["cle"] != "mail-000" for item in restantes)

    assert mails_ignores.retirer(chemin, "mail-119") is True
    assert mails_ignores.retirer(chemin, "mail-119") is False
    assert len(mails_ignores.lister(chemin)) == 99

    # Ecriture impossible : la fonction ne leve pas et garde l'ancien fichier.
    with monkeypatch.context() as contexte:
        contexte.setattr(
            mails_ignores.os,
            "replace",
            lambda *_a, **_k: (_ for _ in ()).throw(OSError("disque")),
        )
        assert mails_ignores.ajouter(chemin, {**entree, "cle": "nouveau"}) is None
        assert mails_ignores.retirer(chemin, str(restantes[0]["cle"])) is False
    assert mails_ignores.trouver(chemin, "nouveau") is None
    assert mails_ignores.trouver(chemin, str(restantes[0]["cle"])) is not None
    chemin.write_text("{invalide", encoding="utf-8")
    assert mails_ignores.lister(chemin) == []


# ---------------------------------------------------------------------------
# Gmail / Orange : faux serveur IMAP
# ---------------------------------------------------------------------------
def _message_mail(
    sujet: str = "Votre commande",
    *,
    message_id: str | None = "<ignore@example.com>",
    date: str = "Thu, 05 Nov 2026 10:00:00 +0100",
    expediteur: str = "Boutique <boutique@example.com>",
    corps: str = "Bonjour",
    pieces: list[tuple[str, bytes]] | None = None,
) -> bytes:
    message = EmailMessage()
    message["Subject"] = sujet
    message["From"] = expediteur
    message["To"] = "moi@example.com"
    message["Date"] = date
    if message_id is not None:
        message["Message-ID"] = message_id
    message.set_content(corps)
    if pieces is None:
        pieces = [("recu.pdf", b"%PDF-1.7 recu")]
    for nom, contenu in pieces:
        message.add_attachment(
            contenu, maintype="application", subtype="pdf", filename=nom
        )
    return message.as_bytes()


class ImapFactice:
    """Serveur IMAP en mémoire qui note toutes les commandes reçues."""

    def __init__(self, hote: str, port: int, **kwargs: object) -> None:
        self.hote = hote
        self.port = port
        self.kwargs = kwargs
        self.commandes: list[tuple[object, ...]] = []
        self.recherches: list[str] = []
        self.select_appele: list[tuple[str, bool]] = []
        self.fetch_appeles: list[tuple[bytes, str]] = []
        self.messages: dict[bytes, bytes] = {}
        self.entetes: dict[bytes, bytes] = {}
        self.par_message_id: dict[str, list[bytes]] = {}
        self.non_lus: bytes = b""
        self.lus: bytes = b""
        self.uidvalidite: bytes = b""
        # Correspondance numero de sequence -> vrai UID IMAP (identite par
        # defaut). Permet de verifier que le code ne confond pas les deux.
        self.uids: dict[bytes, bytes] = {}
        self.recherches_uid: list[str] = []
        self.uid_fetch_appeles: list[tuple[bytes, str]] = []
        self.erreur_xgmraw = False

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
        assert readonly is True
        self.select_appele.append((nom, readonly))
        return "OK", [b"1"]

    def response(self, cle: str) -> tuple[str, list[bytes | None]]:
        self.commandes.append(("response", cle))
        if cle.upper() == "UIDVALIDITY" and self.uidvalidite:
            return cle, [self.uidvalidite]
        return cle, [None]

    def search(self, charset: str | None, *criteres: str) -> tuple[str, list[bytes]]:
        self.commandes.append(("search", *criteres))
        texte = " ".join(str(critere) for critere in criteres)
        self.recherches.append(texte)
        if "X-GM-RAW" in texte:
            if self.erreur_xgmraw:
                raise gmail_fetcher.imaplib.IMAP4.error("X-GM-RAW indisponible")
            return "OK", [self.lus if "is:read" in texte else self.non_lus]
        if "HEADER" in texte:
            valeur = str(criteres[-1]).strip('"')
            for message_id, uids in self.par_message_id.items():
                if valeur in (message_id, message_id.strip("<>")):
                    return "OK", [b" ".join(uids)]
            return "OK", [b""]
        if "SEEN" in criteres:
            return "OK", [self.lus]
        return "OK", [self.non_lus]

    def fetch(self, uid: bytes, specification: str) -> tuple[str, list[object]]:
        self.commandes.append(("fetch", uid, specification))
        self.fetch_appeles.append((uid, specification))
        if specification.replace(" ", "").upper() == "(UID)":
            uid_reel = self.uids.get(uid, uid)
            if uid_reel not in self.messages and uid_reel not in self.entetes:
                return "OK", [None]
            # Comme imaplib sans litteral : une reponse en octets, pas un couple.
            return "OK", [uid + b" (UID " + uid_reel + b")"]
        if b"," in uid:
            reponse: list[object] = []
            for numero in uid.split(b","):
                if "HEADER.FIELDS" in specification:
                    reponse.append(
                        (
                            numero + b" (BODY[HEADER.FIELDS (MESSAGE-ID)] {0}",
                            self.entetes.get(numero, b""),
                        )
                    )
                else:
                    reponse.append(
                        (numero + b" (RFC822 {0}", self.messages.get(numero, b""))
                    )
                reponse.append(b")")
            return "OK", reponse
        if "HEADER.FIELDS" in specification:
            return "OK", [(b"", self.entetes.get(uid, b""))]
        return "OK", [(b"", self.messages.get(uid, b""))]

    def uid(self, command: str, *args: object) -> tuple[str, list[object]]:
        command = command.upper()
        self.commandes.append(("uid", command, *args))
        if command == "SEARCH":
            criteres = [str(critere) for critere in args]
            self.recherches_uid.append(" ".join(criteres))
            statut, donnees = self.search(None, *criteres)
            sequences = (donnees[0] or b"").split() if donnees else []
            return statut, [
                b" ".join(self.uids.get(sequence, sequence) for sequence in sequences)
            ]
        if command == "FETCH":
            uid = args[0]
            specification = args[1]
            assert isinstance(uid, (bytes, str))
            assert isinstance(specification, str)
            if isinstance(uid, str):
                uid = uid.encode("ascii")
            self.uid_fetch_appeles.append((uid, specification))
            self.fetch_appeles.append((uid, specification))
            if b"," in uid:
                reponse: list[object] = []
                for numero in uid.split(b","):
                    if "HEADER.FIELDS" in specification:
                        prefixe = numero + b" (UID " + numero + b" BODY[HEADER.FIELDS (MESSAGE-ID)] {0}"
                        contenu = self.entetes.get(numero, b"")
                    else:
                        prefixe = numero + b" (UID " + numero + b" RFC822 {0}"
                        contenu = self.messages.get(numero, b"")
                    reponse.append((prefixe, contenu))
                    reponse.append(b")")
                return "OK", reponse
            if "HEADER.FIELDS" in specification:
                contenu = self.entetes.get(uid, b"")
            else:
                contenu = self.messages.get(uid, b"")
            return "OK", [(uid + b" (UID " + uid + b" {0}", contenu), b")"]
        raise AssertionError(f"Commande UID inattendue : {command}")

    def close(self) -> None:
        self.commandes.append(("close",))

    def logout(self) -> None:
        self.commandes.append(("logout",))


def _configurer_gmail(
    monkeypatch: pytest.MonkeyPatch, adresse: str, client: ImapFactice
) -> None:
    monkeypatch.setattr(gmail_fetcher, "est_configure", lambda: True)
    monkeypatch.setattr(
        gmail_fetcher, "get_gmail_identifiants", lambda: (adresse, "secret")
    )
    monkeypatch.setattr(gmail_fetcher.imaplib, "IMAP4_SSL", lambda *_a, **_k: client)
    monkeypatch.setattr(gmail_fetcher.ssl, "create_default_context", lambda: object())


def _commandes_ecriture(client: ImapFactice) -> list[tuple[object, ...]]:
    return [
        commande
        for commande in client.commandes
        if str(commande[0]).lower() in {"store", "copy", "expunge", "append", "delete"}
    ]


def test_gmail_liste_un_mail_lu_avec_pdf_sans_le_marquer_lu(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.messages[b"7"] = _message_mail("Votre commande 4821")
    client.entetes[b"7"] = b"Message-ID: <ignore@example.com>\r\n"
    client.lus = b"7"
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)

    destination = tmp_path / "entree"
    assert gmail_fetcher.recuperer_factures(destination, limite=10) == []
    assert list(destination.glob("*.pdf")) == []

    mails = gmail_fetcher.lister_mails_ignores()
    assert len(mails) == 1
    mail = mails[0]
    assert mail["boite"] == "Gmail"
    assert mail["fournisseur"] == "gmail"
    assert mail["objet"] == "Votre commande 4821"
    assert "Boutique" in mail["expediteur"]
    assert mail["date"] == "2026-11-05"
    assert mail["pieces"] == ["recu.pdf"]
    assert "déjà lu" in mail["raison"]
    assert "message_id" not in mail
    assert "uid" not in mail

    vus = json.loads(Path(gmail_fetcher.FICHIER_VUS).read_text(encoding="utf-8"))
    assert "<ignore@example.com>" in vus
    assert any("is:read has:attachment filename:pdf" in r for r in client.recherches)
    assert client.select_appele and all(readonly for _, readonly in client.select_appele)
    assert _commandes_ecriture(client) == []

    # Un second passage ne remet pas le même mail dans la liste.
    assert gmail_fetcher.recuperer_factures(destination, limite=10) == []
    assert len(gmail_fetcher.lister_mails_ignores()) == 1


def test_gmail_scan_echec_ecriture_ne_marque_pas_le_mail_comme_vu(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.messages[b"7"] = _message_mail("Votre commande")
    client.entetes[b"7"] = b"Message-ID: <ignore@example.com>\r\n"
    client.lus = b"7"
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    monkeypatch.setattr(gmail_fetcher.mails_ignores, "ajouter", lambda *_a, **_k: None)

    assert gmail_fetcher.recuperer_factures(tmp_path / "entree", limite=10) == []
    assert gmail_fetcher.lister_mails_ignores() == []
    chemin_vus = Path(gmail_fetcher.FICHIER_VUS)
    vus = json.loads(chemin_vus.read_text(encoding="utf-8")) if chemin_vus.exists() else []
    assert "<ignore@example.com>" not in vus


def test_gmail_orange_utilise_seen_et_ignore_les_mails_sans_pdf(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.orange.fr", 993)
    client.messages[b"7"] = _message_mail("Votre commande", message_id="<lu@orange.fr>")
    client.messages[b"8"] = _message_mail(
        "Newsletter", message_id="<sans-pdf@orange.fr>", pieces=[]
    )
    client.entetes[b"7"] = b"Message-ID: <lu@orange.fr>\r\n"
    client.entetes[b"8"] = b"Message-ID: <sans-pdf@orange.fr>\r\n"
    client.lus = b"7 8"
    _configurer_gmail(monkeypatch, "moi@orange.fr", client)

    assert gmail_fetcher.recuperer_factures(tmp_path / "entree", limite=10) == []
    mails = gmail_fetcher.lister_mails_ignores()
    assert len(mails) == 1
    assert mails[0]["boite"] == "Orange"
    assert mails[0]["pieces"] == ["recu.pdf"]
    assert any("SEEN" in r for r in client.recherches)
    assert _commandes_ecriture(client) == []


def _entree_gmail(
    identifiant: str = "<ignore@example.com>", uid: str = "7", pieces: list[str] | None = None
) -> dict[str, object]:
    return {
        "cle": mails_ignores.cle_mail("gmail", identifiant),
        "fournisseur": "gmail",
        "message_id": identifiant,
        "uid": uid,
        "boite": "Gmail",
        "objet": "Votre commande",
        "expediteur": "Boutique <boutique@example.com>",
        "date": "2026-11-05",
        "pieces": pieces or ["recu.pdf", "annexe.pdf"],
        "raison": "Mail déjà lu",
    }


def test_gmail_recuperation_manuelle_lecture_seule_et_sans_ecrasement(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.messages[b"7"] = _message_mail(
        pieces=[
            ("recu.pdf", b"%PDF-1.7 recu"),
            ("annexe.pdf", b"%PDF-1.7 annexe"),
        ]
    )
    client.entetes[b"7"] = b"Message-ID: <ignore@example.com>\r\n"
    client.par_message_id["<ignore@example.com>"] = [b"7"]
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)

    destination = tmp_path / "entree"
    destination.mkdir(parents=True, exist_ok=True)
    ancien = destination / "recu.pdf"
    ancien.write_bytes(b"ancien fichier")
    entree = _entree_gmail()
    mails_ignores.ajouter(gmail_fetcher.chemin_mails_ignores(), entree)

    fichiers = gmail_fetcher.recuperer_mail_ignore(str(entree["cle"]), destination)

    assert {f.name for f in fichiers} == {"recu__1.pdf", "annexe.pdf"}
    assert (destination / "recu__1.pdf").read_bytes() == b"%PDF-1.7 recu"
    assert (destination / "annexe.pdf").read_bytes() == b"%PDF-1.7 annexe"
    assert ancien.read_bytes() == b"ancien fichier"
    assert gmail_fetcher.lister_mails_ignores() == []
    vus = json.loads(Path(gmail_fetcher.FICHIER_VUS).read_text(encoding="utf-8"))
    assert "<ignore@example.com>" in vus
    assert client.select_appele and all(readonly for _, readonly in client.select_appele)
    assert _commandes_ecriture(client) == []
    assert any(
        "HEADER" in str(commande) and "Message-ID" in str(commande)
        for commande in client.commandes
    )
    assert all(
        "BODY.PEEK" in specification or "RFC822" in specification
        for _uid, specification in client.fetch_appeles
    )


def test_gmail_recuperation_manuelle_erreurs(monkeypatch: pytest.MonkeyPatch) -> None:
    with pytest.raises(gmail_fetcher.ErreurGmail, match="plus dans la liste"):
        gmail_fetcher.recuperer_mail_ignore("inconnue")

    entree = _entree_gmail()
    mails_ignores.ajouter(gmail_fetcher.chemin_mails_ignores(), entree)
    monkeypatch.setattr(gmail_fetcher, "est_configure", lambda: False)
    with pytest.raises(gmail_fetcher.ErreurGmail, match="Aucune boîte"):
        gmail_fetcher.recuperer_mail_ignore(str(entree["cle"]))
    assert len(gmail_fetcher.lister_mails_ignores()) == 1

    client = ImapFactice("imap.gmail.com", 993)
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    with pytest.raises(gmail_fetcher.ErreurGmail, match="introuvable"):
        gmail_fetcher.recuperer_mail_ignore(str(entree["cle"]))
    assert len(gmail_fetcher.lister_mails_ignores()) == 1

    client.messages[b"7"] = _message_mail(pieces=[])
    client.entetes[b"7"] = b"Message-ID: <ignore@example.com>\r\n"
    client.par_message_id["<ignore@example.com>"] = [b"7"]
    with pytest.raises(gmail_fetcher.ErreurGmail, match="plus de PDF"):
        gmail_fetcher.recuperer_mail_ignore(str(entree["cle"]))
    assert len(gmail_fetcher.lister_mails_ignores()) == 1


def test_gmail_recuperation_signale_echec_mise_a_jour_liste(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.messages[b"7"] = _message_mail()
    client.entetes[b"7"] = b"Message-ID: <ignore@example.com>\r\n"
    client.par_message_id["<ignore@example.com>"] = [b"7"]
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    entree = _entree_gmail(pieces=["recu.pdf"])
    mails_ignores.ajouter(gmail_fetcher.chemin_mails_ignores(), entree)
    monkeypatch.setattr(
        gmail_fetcher.mails_ignores, "retirer", lambda *_a, **_k: False
    )
    destination = tmp_path / "entree"

    with pytest.raises(gmail_fetcher.ErreurGmail, match="n'a pas pu être mise à jour"):
        gmail_fetcher.recuperer_mail_ignore(str(entree["cle"]), destination)

    assert (destination / "recu.pdf").read_bytes().startswith(b"%PDF")
    assert len(gmail_fetcher.lister_mails_ignores()) == 1


def test_gmail_recuperation_par_uid_si_message_id_inconnu(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.messages[b"8"] = _message_mail(
        "Sans identifiant", message_id="<autre@example.com>"
    )
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    entree = _entree_gmail(identifiant="uid:b'8'", uid="8", pieces=["recu.pdf"])
    mails_ignores.ajouter(gmail_fetcher.chemin_mails_ignores(), entree)

    fichiers = gmail_fetcher.recuperer_mail_ignore(
        str(entree["cle"]), tmp_path / "entree"
    )

    assert [f.name for f in fichiers] == ["recu.pdf"]
    assert gmail_fetcher.lister_mails_ignores() == []
    assert "uid:b'8'" in json.loads(
        Path(gmail_fetcher.FICHIER_VUS).read_text(encoding="utf-8")
    )
    assert _commandes_ecriture(client) == []


def test_gmail_recherche_suivante_ne_relit_pas_les_mails_ignores(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.messages[b"7"] = _message_mail(
        "Votre commande 7",
        message_id="<ignore7@example.com>",
        date="Thu, 05 Nov 2026 10:00:00 +0100",
    )
    client.entetes[b"7"] = b"Message-ID: <ignore7@example.com>\r\n"
    client.lus = b"7"
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    destination = tmp_path / "entree"

    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert [m["objet"] for m in gmail_fetcher.lister_mails_ignores()] == [
        "Votre commande 7"
    ]
    fetches_apres_premiere = list(client.fetch_appeles)

    # Rien de nouveau : la deuxieme recherche ne relit aucun mail.
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert client.fetch_appeles == fetches_apres_premiere
    assert len(gmail_fetcher.lister_mails_ignores()) == 1

    # Un nouveau mail lu avec PDF est ajoute, sans relire l'ancien.
    client.messages[b"9"] = _message_mail(
        "Votre commande 9",
        message_id="<ignore9@example.com>",
        date="Fri, 06 Nov 2026 10:00:00 +0100",
    )
    client.entetes[b"9"] = b"Message-ID: <ignore9@example.com>\r\n"
    client.lus = b"7 9"
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert [m["objet"] for m in gmail_fetcher.lister_mails_ignores()] == [
        "Votre commande 9",
        "Votre commande 7",
    ]
    assert [uid for uid, _spec in client.fetch_appeles].count(b"7") == [
        uid for uid, _spec in fetches_apres_premiere
    ].count(b"7")


def test_gmail_curseur_separe_par_adresse(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.messages[b"7"] = _message_mail("Premier compte", message_id="<un@example.com>")
    client.entetes[b"7"] = b"Message-ID: <un@example.com>\r\n"
    client.lus = b"7"
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    destination = tmp_path / "entree"
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert [m["objet"] for m in gmail_fetcher.lister_mails_ignores()] == [
        "Premier compte"
    ]

    # Une autre boite a son propre curseur : son mail n'est pas ignore.
    client.messages[b"7"] = _message_mail("Second compte", message_id="<deux@example.com>")
    client.entetes[b"7"] = b"Message-ID: <deux@example.com>\r\n"
    _configurer_gmail(monkeypatch, "autre@gmail.com", client)
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert [m["objet"] for m in gmail_fetcher.lister_mails_ignores()] == [
        "Premier compte",
        "Second compte",
    ]


def test_gmail_plus_de_20_nouveaux_mails_ne_perd_aucun_mail(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.messages[b"1"] = _message_mail("Facture 1", message_id="<f1@example.com>")
    client.entetes[b"1"] = b"Message-ID: <f1@example.com>\r\n"
    client.lus = b"1"
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    destination = tmp_path / "entree"

    # Premier passage : le curseur part du mail deja present (UID 1).
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert len(gmail_fetcher.lister_mails_ignores()) == 1

    # 25 nouveaux mails lus arrivent apres le curseur.
    for numero in range(2, 27):
        uid = str(numero).encode()
        client.messages[uid] = _message_mail(
            f"Facture {numero}",
            message_id=f"<f{numero}@example.com>",
        )
        client.entetes[uid] = f"Message-ID: <f{numero}@example.com>\r\n".encode()
    client.lus = b" ".join(str(numero).encode() for numero in range(1, 27))

    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert len(gmail_fetcher.lister_mails_ignores()) == 21

    # Le curseur n'a pas avance : la recherche suivante reprend les 5 mails
    # restants au lieu de les perdre.
    gmail_fetcher.recuperer_factures(destination, limite=10)
    objets = {m["objet"] for m in gmail_fetcher.lister_mails_ignores()}
    assert objets == {f"Facture {numero}" for numero in range(1, 27)}

    # Une fois tout examine, plus aucun mail n'est relu.
    fetches_avant = list(client.fetch_appeles)
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert client.fetch_appeles == fetches_avant


def test_gmail_premiere_recherche_garde_les_20_mails_les_plus_recents(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    for numero in range(1, 26):
        uid = str(numero).encode()
        client.messages[uid] = _message_mail(
            f"Facture {numero}",
            message_id=f"<f{numero}@example.com>",
        )
        client.entetes[uid] = f"Message-ID: <f{numero}@example.com>\r\n".encode()
    client.lus = b" ".join(str(numero).encode() for numero in range(1, 26))
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    destination = tmp_path / "entree"

    # Sans curseur connu, on liste les 20 mails les plus recents puis le
    # curseur avance au plus recent : pas de parcours sans fin des anciens.
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert len(gmail_fetcher.lister_mails_ignores()) == 20
    fetches_avant = list(client.fetch_appeles)
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert client.fetch_appeles == fetches_avant


def test_gmail_migration_reprend_le_plus_recent_meme_boite_invalide(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.messages[b"7"] = _message_mail("Ancien mail", message_id="<old@example.com>")
    client.entetes[b"7"] = b"Message-ID: <old@example.com>\r\n"
    client.messages[b"9"] = _message_mail("Nouveau mail", message_id="<new@example.com>")
    client.entetes[b"9"] = b"Message-ID: <new@example.com>\r\n"
    client.lus = b"7 9"
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    ancienne = _entree_gmail("<old@example.com>", "7")
    ancienne["boite"] = "F523A093185.pdf"
    assert mails_ignores.ajouter(gmail_fetcher.chemin_mails_ignores(), ancienne)

    gmail_fetcher.recuperer_factures(tmp_path / "entree", limite=10)

    # L'ancien mail (UID 7) n'est pas relu ; seul le nouveau (UID 9) est ajoute.
    telechargements = [
        uid for uid, spec in client.fetch_appeles if "RFC822" in spec
    ]
    assert b"7" not in telechargements
    assert b"9" in telechargements
    objets = {m["objet"] for m in gmail_fetcher.lister_mails_ignores()}
    assert "Nouveau mail" in objets
    assert "Ancien mail" not in objets


def test_gmail_migration_plus_de_20_nouveaux_mails_ne_perd_aucun_mail(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.messages[b"7"] = _message_mail("Ancien mail", message_id="<old@example.com>")
    client.entetes[b"7"] = b"Message-ID: <old@example.com>\r\n"
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    ancienne = _entree_gmail("<old@example.com>", "7")
    assert mails_ignores.ajouter(gmail_fetcher.chemin_mails_ignores(), ancienne)

    # 25 nouveaux mails lus arrivent apres l'ancien mail (UID 7).
    for numero in range(8, 33):
        uid = str(numero).encode()
        client.messages[uid] = _message_mail(
            f"Nouveau {numero}",
            message_id=f"<n{numero}@example.com>",
        )
        client.entetes[uid] = f"Message-ID: <n{numero}@example.com>\r\n".encode()
    client.lus = b" ".join(str(numero).encode() for numero in range(7, 33))
    destination = tmp_path / "entree"

    # La migration fixe le curseur a 7 : les 20 plus recents sont listes,
    # puis les 5 restants le sont a la recherche suivante.
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert len(gmail_fetcher.lister_mails_ignores()) == 21
    gmail_fetcher.recuperer_factures(destination, limite=10)
    mails = gmail_fetcher.lister_mails_ignores()
    assert len(mails) == 26
    assert {f"Nouveau {n}" for n in range(8, 33)} <= {m["objet"] for m in mails}

    fetches_avant = list(client.fetch_appeles)
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert client.fetch_appeles == fetches_avant


def test_gmail_mails_sans_message_id_ne_bloquent_pas_la_recherche(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.messages[b"1"] = _message_mail("Ancien mail", message_id="<old@example.com>")
    client.entetes[b"1"] = b"Message-ID: <old@example.com>\r\n"
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    ancienne = _entree_gmail("<old@example.com>", "1")
    assert mails_ignores.ajouter(gmail_fetcher.chemin_mails_ignores(), ancienne)

    for numero in range(2, 27):
        uid = str(numero).encode()
        client.messages[uid] = _message_mail(f"Sans id {numero}", message_id=None)
        client.entetes[uid] = b""
    client.lus = b" ".join(str(numero).encode() for numero in range(1, 27))
    destination = tmp_path / "entree"

    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert len(gmail_fetcher.lister_mails_ignores()) == 21
    gmail_fetcher.recuperer_factures(destination, limite=10)
    mails = gmail_fetcher.lister_mails_ignores()
    assert len(mails) == 26
    assert {f"Sans id {n}" for n in range(2, 27)} <= {m["objet"] for m in mails}

    fetches_avant = list(client.fetch_appeles)
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert client.fetch_appeles == fetches_avant


def test_gmail_curseur_suit_uidvalidity(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.uidvalidite = b"1"
    client.messages[b"7"] = _message_mail("Ancien message", message_id="<v1@example.com>")
    client.entetes[b"7"] = b"Message-ID: <v1@example.com>\r\n"
    client.lus = b"7"
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    destination = tmp_path / "entree"
    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert len(gmail_fetcher.lister_mails_ignores()) == 1

    # Gmail reinitialise les UID (UIDVALIDITY change) : les nouveaux UID plus
    # petits ne doivent pas etre ignores par l'ancien curseur.
    client.uidvalidite = b"2"
    client.messages = {
        b"3": _message_mail("Nouveau message", message_id="<v2@example.com>")
    }
    client.entetes = {b"3": b"Message-ID: <v2@example.com>\r\n"}
    client.lus = b"3"
    gmail_fetcher.recuperer_factures(destination, limite=10)
    objets = {m["objet"] for m in gmail_fetcher.lister_mails_ignores()}
    assert objets == {"Ancien message", "Nouveau message"}


def test_gmail_curseur_utilise_les_vrais_uid_imap(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.uidvalidite = b"11"
    # Les numeros de sequence (1, 2) different des vrais UID IMAP (501, 502).
    client.uids = {b"1": b"501", b"2": b"502"}
    for uid in client.uids.values():
        client.messages[uid] = _message_mail(
            f"Facture {uid.decode()}", message_id=f"<f{uid.decode()}@example.com>"
        )
        client.entetes[uid] = f"Message-ID: <f{uid.decode()}@example.com>\r\n".encode()
    client.lus = b"1 2"
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    destination = tmp_path / "entree"
    cle = gmail_fetcher._cle_curseur("Gmail", "11")

    gmail_fetcher.recuperer_factures(destination, limite=10)

    assert len(gmail_fetcher.lister_mails_ignores()) == 2
    curseurs = json.loads(
        gmail_fetcher.chemin_curseurs_ignores().read_text(encoding="utf-8")
    )
    assert curseurs == {cle: 502}
    assert any("X-GM-RAW" in recherche for recherche in client.recherches_uid)

    # Un ancien mail est supprime : les numeros de sequence se decalent. Le
    # nouveau mail lu (UID 503) prend la sequence 2, deja depassee par
    # l'ancien curseur en numero de sequence : seul un curseur en UID le voit.
    client.uids = {b"1": b"502", b"2": b"503"}
    client.messages[b"503"] = _message_mail(
        "Facture 503", message_id="<f503@example.com>"
    )
    client.entetes[b"503"] = b"Message-ID: <f503@example.com>\r\n"
    client.lus = b"1 2"
    avant = len(client.uid_fetch_appeles)

    gmail_fetcher.recuperer_factures(destination, limite=10)

    objets = {mail["objet"] for mail in gmail_fetcher.lister_mails_ignores()}
    assert objets == {"Facture 501", "Facture 502", "Facture 503"}
    telechargements = [
        uid
        for uid, spec in client.uid_fetch_appeles[avant:]
        if "RFC822" in spec
    ]
    assert b"503" in telechargements
    assert b"502" not in telechargements
    curseurs = json.loads(
        gmail_fetcher.chemin_curseurs_ignores().read_text(encoding="utf-8")
    )
    assert curseurs[cle] == 503


def test_gmail_repli_sur_seen_renvoie_aussi_des_uid(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.uidvalidite = b"11"
    client.uids = {b"1": b"501"}
    client.messages[b"501"] = _message_mail(
        "Facture 501", message_id="<f501@example.com>"
    )
    client.entetes[b"501"] = b"Message-ID: <f501@example.com>\r\n"
    client.lus = b"1"
    # La recherche avancee de Gmail echoue : le repli SEEN doit rester en UID.
    client.erreur_xgmraw = True
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)

    gmail_fetcher.recuperer_factures(tmp_path / "entree", limite=10)

    assert [mail["objet"] for mail in gmail_fetcher.lister_mails_ignores()] == [
        "Facture 501"
    ]
    curseurs = json.loads(
        gmail_fetcher.chemin_curseurs_ignores().read_text(encoding="utf-8")
    )
    assert curseurs[gmail_fetcher._cle_curseur("Gmail", "11")] == 501
    assert any("SEEN" in recherche for recherche in client.recherches_uid)


def test_gmail_ancien_curseur_en_sequence_devient_un_vrai_uid(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.gmail.com", 993)
    client.uidvalidite = b"11"
    client.uids = {b"1": b"501", b"2": b"502", b"3": b"503"}
    for uid in client.uids.values():
        client.messages[uid] = _message_mail(
            f"Facture {uid.decode()}", message_id=f"<f{uid.decode()}@example.com>"
        )
        client.entetes[uid] = f"Message-ID: <f{uid.decode()}@example.com>\r\n".encode()
    client.lus = b"1 2 3"
    _configurer_gmail(monkeypatch, "moi@gmail.com", client)
    chemin = gmail_fetcher.chemin_curseurs_ignores()
    chemin.parent.mkdir(parents=True, exist_ok=True)
    # Ancien format : numero de sequence 2 (les mails 501 et 502 sont deja
    # passes). Le mail 503 est plus recent et doit etre examine.
    chemin.write_text(json.dumps({"moi@gmail.com|Gmail|11": 2}), encoding="utf-8")

    gmail_fetcher.recuperer_factures(tmp_path / "entree", limite=10)

    assert [mail["objet"] for mail in gmail_fetcher.lister_mails_ignores()] == [
        "Facture 503"
    ]
    assert (b"2", "(UID)") in client.fetch_appeles
    curseurs = json.loads(chemin.read_text(encoding="utf-8"))
    assert curseurs[gmail_fetcher._cle_curseur("Gmail", "11")] == 503
    assert curseurs == {"moi@gmail.com|Gmail|11": 2, gmail_fetcher._cle_curseur("Gmail", "11"): 503}


def test_orange_continue_les_mails_lus_plus_anciens_apres_la_limite(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client = ImapFactice("imap.orange.fr", 993)
    for numero in range(2, 22):
        uid = str(numero).encode()
        client.messages[uid] = _message_mail(
            "Newsletter",
            message_id=f"<n{numero}@orange.fr>",
            pieces=[],
        )
        client.entetes[uid] = f"Message-ID: <n{numero}@orange.fr>\r\n".encode()
    client.messages[b"1"] = _message_mail(
        "Votre facture", message_id="<facture@orange.fr>"
    )
    client.entetes[b"1"] = b"Message-ID: <facture@orange.fr>\r\n"
    client.lus = b" ".join(str(numero).encode() for numero in range(1, 22))
    _configurer_gmail(monkeypatch, "moi@orange.fr", client)
    destination = tmp_path / "entree"

    gmail_fetcher.recuperer_factures(destination, limite=10)
    assert gmail_fetcher.lister_mails_ignores() == []
    gmail_fetcher.recuperer_factures(destination, limite=10)
    mails = gmail_fetcher.lister_mails_ignores()
    assert [m["objet"] for m in mails] == ["Votre facture"]


# ---------------------------------------------------------------------------
# Outlook / Microsoft Graph
# ---------------------------------------------------------------------------
@pytest.fixture
def outlook_isole(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    monkeypatch.setattr(of, "OUTLOOK_JETON", tmp_path / "outlook_token.json")
    monkeypatch.setattr(of, "FICHIER_DOSSIERS", tmp_path / "outlook_dossiers.json")
    monkeypatch.setattr(of, "FICHIER_VUS", tmp_path / "outlook_vus.json")
    monkeypatch.setattr(of, "CONFIG_DIR", tmp_path)
    return tmp_path


def _configurer_outlook(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(of, "est_configure", lambda: True)
    monkeypatch.setattr(of, "est_connecte", lambda: True)
    monkeypatch.setattr(of, "jeton_valide", lambda: "jeton")


def _entree_outlook(
    identifiant: str = "m1", pieces: list[str] | None = None
) -> dict[str, object]:
    return {
        "cle": mails_ignores.cle_mail("outlook", identifiant),
        "fournisseur": "outlook",
        "message_id": identifiant,
        "boite": "Outlook",
        "objet": "Votre commande",
        "expediteur": "Boutique <boutique@example.com>",
        "date": "2026-11-06",
        "pieces": pieces or ["recu.pdf", "annexe.pdf"],
        "raison": "Objet ou texte sans mot-clé facture",
    }


def test_outlook_liste_les_mails_sans_mot_cle_avec_pdf(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    destination = outlook_isole / "entree"
    _configurer_outlook(monkeypatch)
    monkeypatch.setattr(of, "_dossiers_a_examiner", lambda _j: [{"id": "inbox", "nom": "Boîte"}])
    monkeypatch.setattr(
        of,
        "_messages_a_examiner",
        lambda *_a, **_k: [
            {
                "id": "m1",
                "subject": "Votre commande",
                "bodyPreview": "Merci",
                "receivedDateTime": "2026-11-06T09:30:00Z",
                "from": {
                    "emailAddress": {
                        "name": "Boutique",
                        "address": "boutique@example.com",
                    }
                },
            },
            {
                "id": "m2",
                "subject": "Bonjour",
                "bodyPreview": "",
                "receivedDateTime": "2026-11-05T08:00:00Z",
                "from": {"emailAddress": {"address": "sanspdf@example.com"}},
            },
            {
                "id": "m3",
                "subject": "Facture 120,00 €",
                "bodyPreview": "",
                "receivedDateTime": "2026-11-04T07:00:00Z",
                "from": {"emailAddress": {"name": "Fournisseur", "address": "f@example.com"}},
            },
        ],
    )
    pieces = {
        "m1": [
            {"id": "a1", "name": "recu.pdf", "contentType": "application/pdf", "size": 20},
            {"id": "a2", "name": "note.txt", "contentType": "text/plain", "size": 5},
        ],
        "m2": [{"id": "a3", "name": "note.txt", "contentType": "text/plain", "size": 5}],
        "m3": [{"id": "a4", "name": "facture.pdf", "contentType": "application/pdf", "size": 20}],
    }
    telecharges: list[str] = []
    monkeypatch.setattr(of, "_pieces_jointes", lambda _j, mid: pieces[mid])
    monkeypatch.setattr(
        of,
        "_telecharger",
        lambda url, _j: (telecharges.append(url), b"%PDF-1.7 contenu")[1],
    )

    fichiers = of.recuperer_factures(destination, limite=10)

    assert [f.name for f in fichiers] == ["facture.pdf"]
    assert len(telecharges) == 1
    assert "m1" not in telecharges[0]
    mails = of.lister_mails_ignores()
    assert len(mails) == 1
    mail = mails[0]
    assert mail["boite"] == "Outlook"
    assert mail["fournisseur"] == "outlook"
    assert mail["objet"] == "Votre commande"
    assert "Boutique" in mail["expediteur"]
    assert mail["date"] == "2026-11-06"
    assert mail["pieces"] == ["recu.pdf"]
    assert "mot-clé" in mail["raison"]
    assert "message_id" not in mail
    vus = json.loads(of.FICHIER_VUS.read_text(encoding="utf-8"))
    assert {"m1", "m2", "m3"} <= set(vus)


def test_outlook_scan_echec_ecriture_ne_marque_pas_le_mail_comme_vu(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _configurer_outlook(monkeypatch)
    monkeypatch.setattr(of, "_dossiers_a_examiner", lambda _j: [{"id": "inbox", "nom": "Boîte"}])
    monkeypatch.setattr(
        of,
        "_messages_a_examiner",
        lambda *_a, **_k: [{"id": "m1", "subject": "Votre commande"}],
    )
    monkeypatch.setattr(
        of,
        "_pieces_jointes",
        lambda _j, _m: [
            {"id": "a1", "name": "recu.pdf", "contentType": "application/pdf", "size": 20}
        ],
    )
    monkeypatch.setattr(of.mails_ignores, "ajouter", lambda *_a, **_k: None)

    assert of.recuperer_factures(outlook_isole / "entree", limite=10) == []
    assert of.lister_mails_ignores() == []
    vus = json.loads(of.FICHIER_VUS.read_text(encoding="utf-8"))
    assert "m1" not in vus


def test_outlook_ignore_sans_pdf_ou_trop_gros_sans_telecharger(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    destination = outlook_isole / "entree"
    _configurer_outlook(monkeypatch)
    monkeypatch.setattr(of, "_dossiers_a_examiner", lambda _j: [{"id": "inbox", "nom": "Boîte"}])
    monkeypatch.setattr(
        of,
        "_messages_a_examiner",
        lambda *_a, **_k: [
            {"id": "m1", "subject": "Sans PDF"},
            {"id": "m2", "subject": "PDF trop gros"},
        ],
    )
    monkeypatch.setattr(
        of,
        "_pieces_jointes",
        lambda _j, mid: (
            [{"id": "a1", "name": "note.txt", "contentType": "text/plain", "size": 5}]
            if mid == "m1"
            else [
                {
                    "id": "a2",
                    "name": "enorme.pdf",
                    "contentType": "application/pdf",
                    "size": 10**9,
                }
            ]
        ),
    )
    monkeypatch.setattr(
        of,
        "_telecharger",
        lambda *_a, **_k: (_ for _ in ()).throw(AssertionError("ne doit pas télécharger")),
    )

    assert of.recuperer_factures(destination, limite=10) == []
    assert of.lister_mails_ignores() == []
    vus = json.loads(of.FICHIER_VUS.read_text(encoding="utf-8"))
    assert {"m1", "m2"} <= set(vus)


def test_outlook_reprend_les_anciens_mails_ignores_une_seule_fois(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _configurer_outlook(monkeypatch)
    of.FICHIER_VUS.write_text(json.dumps(["m1", "m2"]), encoding="utf-8")
    monkeypatch.setattr(of, "_dossiers_a_examiner", lambda _j: [{"id": "inbox", "nom": "Boîte"}])
    monkeypatch.setattr(of, "_messages_a_examiner", lambda *_a, **_k: [])
    appels_pieces: list[str] = []
    messages_anciens = [
        {
            "id": "m1",
            "subject": "Votre commande",
            "bodyPreview": "Merci",
            "receivedDateTime": "2026-10-01T09:00:00Z",
            "from": {"emailAddress": {"name": "Boutique", "address": "b@example.com"}},
        },
        {
            "id": "m2",
            "subject": "Facture 120,00 €",
            "bodyPreview": "",
            "receivedDateTime": "2026-09-01T09:00:00Z",
        },
    ]

    def requete_json(url: str, **_kwargs: object) -> dict[str, object]:
        if "/mailFolders/" in url:
            return {"value": messages_anciens}
        if "/messages/m1/attachments" in url:
            appels_pieces.append("m1")
            return {
                "value": [
                    {
                        "id": "a1",
                        "name": "recu.pdf",
                        "contentType": "application/pdf",
                        "size": 20,
                    }
                ]
            }
        if "/messages/m2/attachments" in url:
            appels_pieces.append("m2")
            raise AssertionError("un mail avec mot-clé ne doit pas être relu")
        raise AssertionError(f"URL inattendue : {url}")

    monkeypatch.setattr(of, "_requete_json", requete_json)

    assert of.recuperer_factures(outlook_isole / "entree", limite=10) == []
    mails = of.lister_mails_ignores()
    assert [mail["objet"] for mail in mails] == ["Votre commande"]
    assert mails[0]["pieces"] == ["recu.pdf"]
    assert appels_pieces == ["m1"]
    vus = json.loads(of.FICHIER_VUS.read_text(encoding="utf-8"))
    assert of.MARQUEUR_IGNORES in vus

    # La reprise n'est faite qu'une fois : le marqueur est mémorisé.
    assert of.recuperer_factures(outlook_isole / "entree", limite=10) == []
    assert appels_pieces == ["m1"]
    assert len(of.lister_mails_ignores()) == 1


def test_outlook_incident_pieces_jointes_ne_perd_pas_le_mail(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _configurer_outlook(monkeypatch)
    monkeypatch.setattr(of, "_dossiers_a_examiner", lambda _j: [{"id": "inbox", "nom": "Boîte"}])
    monkeypatch.setattr(
        of,
        "_messages_a_examiner",
        lambda *_a, **_k: [{"id": "m1", "subject": "Votre commande"}],
    )
    monkeypatch.setattr(
        of,
        "_pieces_jointes",
        lambda *_a, **_k: (_ for _ in ()).throw(RuntimeError("coupure")),
    )

    assert of.recuperer_factures(outlook_isole / "entree", limite=10) == []
    assert of.lister_mails_ignores() == []
    vus = json.loads(of.FICHIER_VUS.read_text(encoding="utf-8"))
    assert "m1" not in vus


def test_outlook_recuperation_manuelle_get_seulement_et_sans_ecrasement(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _configurer_outlook(monkeypatch)
    entree = _entree_outlook()
    mails_ignores.ajouter(of.chemin_mails_ignores(), entree)
    appels_http: list[tuple[str, str]] = []
    telechargements: list[str] = []
    pieces = [
        {"id": "a1", "name": "recu.pdf", "contentType": "application/pdf", "size": 20},
        {"id": "a2", "name": "annexe.pdf", "contentType": "application/pdf", "size": 20},
        {"id": "a3", "name": "archive.zip", "contentType": "application/zip", "size": 20},
    ]

    def requete_json(
        url: str,
        *,
        methode: str = "GET",
        donnees: dict[str, str] | None = None,
        jeton: str = "",
        delai: float = of.DELAI_RESEAU,
    ) -> dict[str, object]:
        appels_http.append((methode, url))
        return {"value": pieces}

    def telecharger(url: str, jeton: str) -> bytes:
        assert jeton == "jeton"
        telechargements.append(url)
        if "$value" in url and "/a3/" in url:
            raise AssertionError("le ZIP ne doit pas être téléchargé")
        return b"%PDF-1.7 " + url.rsplit("/", 2)[-2].encode("ascii")

    monkeypatch.setattr(of, "_requete_json", requete_json)
    monkeypatch.setattr(of, "_telecharger", telecharger)
    destination = outlook_isole / "entree"
    destination.mkdir(parents=True, exist_ok=True)
    (destination / "recu.pdf").write_bytes(b"ancien")

    fichiers = of.recuperer_mail_ignore(str(entree["cle"]), destination)

    assert {f.name for f in fichiers} == {"recu__1.pdf", "annexe.pdf"}
    assert (destination / "recu.pdf").read_bytes() == b"ancien"
    assert (destination / "recu__1.pdf").read_bytes().startswith(b"%PDF-1.7 a1")
    assert (destination / "annexe.pdf").read_bytes().startswith(b"%PDF-1.7 a2")
    assert len(telechargements) == 2
    assert appels_http and all(methode == "GET" for methode, _url in appels_http)
    assert "/attachments" in appels_http[0][1]
    assert "from" not in appels_http[0][1]  # select des pièces jointes uniquement
    assert of.lister_mails_ignores() == []
    vus = json.loads(of.FICHIER_VUS.read_text(encoding="utf-8"))
    assert "m1" in vus


def test_outlook_recuperation_manuelle_erreurs_et_atomicite(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    with pytest.raises(RuntimeError, match="plus dans la liste"):
        of.recuperer_mail_ignore("inconnue")

    entree = _entree_outlook()
    mails_ignores.ajouter(of.chemin_mails_ignores(), entree)
    monkeypatch.setattr(of, "est_configure", lambda: False)
    with pytest.raises(of.OutlookNonConfigure):
        of.recuperer_mail_ignore(str(entree["cle"]))
    monkeypatch.setattr(of, "est_configure", lambda: True)
    monkeypatch.setattr(of, "est_connecte", lambda: False)
    with pytest.raises(RuntimeError, match="connectée"):
        of.recuperer_mail_ignore(str(entree["cle"]))
    assert len(of.lister_mails_ignores()) == 1

    _configurer_outlook(monkeypatch)
    monkeypatch.setattr(
        of,
        "_pieces_jointes",
        lambda *_a, **_k: (_ for _ in ()).throw(RuntimeError("coupure")),
    )
    with pytest.raises(RuntimeError, match="n'a pas pu être récupéré"):
        of.recuperer_mail_ignore(str(entree["cle"]))
    assert len(of.lister_mails_ignores()) == 1

    destination = outlook_isole / "entree"
    piece_valide = {
        "id": "a1",
        "name": "recu.pdf",
        "contentType": "application/pdf",
        "size": 20,
    }
    piece_enorme = {
        "id": "a2",
        "name": "enorme.pdf",
        "contentType": "application/pdf",
        "size": 10**9,
    }

    # Un PDF trop gros seul : rien d'utilisable, aucun fichier, l'entrée reste.
    monkeypatch.setattr(of, "_pieces_jointes", lambda _j, _m: [piece_enorme])
    monkeypatch.setattr(
        of,
        "_telecharger",
        lambda *_a, **_k: (_ for _ in ()).throw(AssertionError("ne doit pas télécharger")),
    )
    with pytest.raises(RuntimeError, match="plus de PDF"):
        of.recuperer_mail_ignore(str(entree["cle"]), destination)
    assert list(destination.glob("*.pdf")) == []
    assert len(of.lister_mails_ignores()) == 1

    # Un PDF invalide seul : ignoré, rien d'utilisable, l'entrée reste.
    monkeypatch.setattr(of, "_pieces_jointes", lambda _j, _m: [piece_valide])
    monkeypatch.setattr(of, "_telecharger", lambda _url, _j: b"pas un pdf")
    with pytest.raises(RuntimeError, match="plus de PDF"):
        of.recuperer_mail_ignore(str(entree["cle"]), destination)
    assert list(destination.glob("*.pdf")) == []
    assert len(of.lister_mails_ignores()) == 1

    monkeypatch.setattr(of, "_pieces_jointes", lambda _j, _m: [])
    with pytest.raises(RuntimeError, match="plus de PDF"):
        of.recuperer_mail_ignore(str(entree["cle"]), destination)
    assert len(of.lister_mails_ignores()) == 1

    # Un PDF valide + un PDF trop gros : le valide est récupéré, le gros ignoré.
    monkeypatch.setattr(
        of, "_pieces_jointes", lambda _j, _m: [piece_valide, piece_enorme]
    )
    telechargements: list[str] = []
    monkeypatch.setattr(
        of,
        "_telecharger",
        lambda url, _j: (telechargements.append(url), b"%PDF-1.7 ok")[1],
    )
    fichiers = of.recuperer_mail_ignore(str(entree["cle"]), destination)
    assert [f.name for f in fichiers] == ["recu.pdf"]
    assert len(telechargements) == 1
    assert of.lister_mails_ignores() == []


def test_outlook_recuperation_signale_echec_mise_a_jour_liste(
    outlook_isole: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _configurer_outlook(monkeypatch)
    monkeypatch.setattr(
        of,
        "_pieces_jointes",
        lambda _j, _m: [
            {"id": "a1", "name": "recu.pdf", "contentType": "application/pdf", "size": 20}
        ],
    )
    monkeypatch.setattr(of, "_telecharger", lambda _url, _j: b"%PDF-1.7 ok")
    entree = _entree_outlook(pieces=["recu.pdf"])
    mails_ignores.ajouter(of.chemin_mails_ignores(), entree)
    monkeypatch.setattr(of.mails_ignores, "retirer", lambda *_a, **_k: False)
    destination = outlook_isole / "entree"

    with pytest.raises(RuntimeError, match="n'a pas pu être mise à jour"):
        of.recuperer_mail_ignore(str(entree["cle"]), destination)

    assert (destination / "recu.pdf").read_bytes().startswith(b"%PDF")
    assert len(of.lister_mails_ignores()) == 1


def test_outlook_messages_a_examiner_demande_lexpediteur(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    urls: list[str] = []

    def requete_json(url: str, **_kwargs: object) -> dict[str, object]:
        urls.append(url)
        return {"value": []}

    monkeypatch.setattr(of, "_requete_json", requete_json)
    of._messages_a_examiner("jeton", 5, "inbox")

    assert len(urls) == 1
    requete = urllib.parse.parse_qs(urllib.parse.urlparse(urls[0]).query)
    assert "from" in requete["$select"][0].split(",")
