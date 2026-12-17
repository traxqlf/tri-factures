"""Recuperation des factures depuis la boite mail connectee.

Bibliotheque standard uniquement (`imaplib` + `email`), IMAP SSL. Les boites
reconnues sont Gmail (`imap.gmail.com:993`) et Mail Orange / Wanadoo
(`imap.orange.fr:993`) ; le serveur est choisi d'apres le domaine de l'adresse.

Comportement :
- si aucune boite n'est connectee, le module ne fait rien et retourne une
  liste vide : l'utilisateur depose simplement ses PDF dans `entree_factures/` ;
- sinon, les mails contenant des pieces jointes PDF sont analyses et les PDF
  sont enregistres dans `entree_factures/` ;
- un mail qui annonce une facture **sans piece jointe** (Apple, Google,
  operateur, abonnement...) est lui-meme mis en page dans un petit PDF
  (objet, expediteur, date, corps du message) depose dans `entree_factures/` :
  il suit alors exactement le meme circuit que les autres factures.
  Les messages ne sont **jamais** marques comme lus : leur identifiant est
  memorise dans `data/gmail_vus.json` pour ne pas les relire au tri suivant.
- les mails deja lus qui contiennent un PDF ne sont pas recuperes tout seuls :
  ils sont listes dans `data/gmail_mails_ignores.json` pour que l'utilisateur
  choisisse de recuperer le PDF a la main, toujours en lecture seule.

Une erreur reseau/authentification est journalisee puis levee sous forme de
`ErreurGmail`, avec un message lisible. Le pipeline l'intercepte pour ne pas
bloquer le tri, et l'interface l'affiche.

La recherche est confiee a Gmail lui-meme (« non lu » + « piece jointe PDF »
ou « facture / reçu ») quand le serveur le permet : la boite peut contenir des
dizaines de milliers de mails, on ne perd pas les factures parce qu'elles sont
plus anciennes que les cent derniers messages. Chez Orange, la recherche
standard « non lu » + « depuis telle date » est utilisee, puis les mails sont
tries localement. La boite est lue en lecture seule : aucun mail n'est marque
comme lu.

Garantie de non-modification : le module n'envoie que des commandes de lecture
(connexion, liste des dossiers, recherche, telechargement). Il ne cree ni ne
modifie aucun filtre, libelle, dossier, abonnement, reglage ou preference, ne
supprime rien et n'envoie aucun mail. La boite est ouverte avec
`select(readonly=True)`, ce qui fait refuser par Gmail toute tentative de
modification.
"""

from __future__ import annotations

import email
import imaplib
import json
import logging
import os
import re
import ssl
import time
import unicodedata
from dataclasses import dataclass, field
from email.header import decode_header
from email.message import Message
from email.utils import parsedate_to_datetime
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

from src import mails_ignores
from src.config import DATA_DIR, ENTREE_DIR, date_plancher, get_gmail_identifiants

logger = logging.getLogger(__name__)

#: Serveurs IMAP des boites reconnues : domaine -> (serveur, port).
SERVEURS_IMAP = {
    "gmail.com": ("imap.gmail.com", 993),
    "googlemail.com": ("imap.gmail.com", 993),
    "orange.fr": ("imap.orange.fr", 993),
    "wanadoo.fr": ("imap.orange.fr", 993),
}

#: Nom lisible de chaque boite, pour les messages montres a l'utilisateur.
NOMS_BOITES = {
    "gmail.com": "Gmail",
    "googlemail.com": "Gmail",
    "orange.fr": "Orange",
    "wanadoo.fr": "Orange",
}

#: Expediteurs/objets typiques d'une facture fournisseur.
MOTS_CLES_FACTURE = (
    "facture", "invoice", "avoir", "credit note", "releve", "e-facture",
    "efacture", "factur-x", "agiris", "recu", "reçu", "receipt",
)

#: Taille maximale d'une piece jointe traitee (20 Mo).
TAILLE_MAX_OCTETS = 20 * 1024 * 1024

#: Nombre maximal de mails examines par recherche.
LIMITE_DEFAUT = 400

#: Delai maximal d'attente du serveur mail (secondes). Sans cette limite,
#: une connexion coupee reste bloquee indefiniment et le tri ne se termine
#: jamais.
DELAI_IMAP_SECONDES = 30

#: Nombre de tentatives de connexion et pauses entre deux essais (secondes).
#: Une coupure Wi-Fi passagere ne doit pas faire echouer toute la recherche.
TENTATIVES_IMAP = 3
DELAIS_RETENTATIVE_IMAP = (0.5, 1.0)


class ErreurGmail(RuntimeError):
    """Erreur de connexion ou de lecture Gmail/Orange, lisible par l'utilisateur."""

#: Longueur maximale d'un nom de piece jointe enregistre. Windows 11 refuse
#: les chemins complets de plus de 260 caracteres : un nom tres long ferait
#: echouer l'enregistrement de la facture.
LONGUEUR_NOM_FICHIER = 90

#: Recherche confiee a Gmail, en deux passes : Gmail ne sait pas combiner
#: « piece jointe PDF » et un mot-cle dans un meme OU (le filtre l'emporte et
#: les mails sans piece jointe disparaissent). La premiere passe ramene les
#: mails a piece jointe PDF, la seconde ceux qui parlent de facture / recu :
#: beaucoup de fournisseurs ecrivent la facture dans le corps du message, sans
#: aucune piece jointe. Les mails ainsi trouves sont verifies localement avant
#: d'etre transformes en PDF.
RECHERCHE_GMAIL_PDF = "is:unread has:attachment filename:pdf"
RECHERCHE_GMAIL_FACTURES = "is:unread (facture OR factures OR receipt OR invoice)"

#: Mots qui, dans l'objet d'un mail, designent vraiment une facture. « avoir »
#: (verbe) et « releve » (releve de compte) sont volontairement ecartes : trop
#: de mails sans rapport les contiennent.
MOTS_CLES_OBJET = (
    "facture", "e-facture", "efacture", "factur-x", "invoice", "receipt",
    "recu", "reçu",
)


def _sans_accents(texte: str) -> str:
    """Minuscules sans accents, pour comparer « recu » et « reçu »."""
    decompose = unicodedata.normalize("NFKD", str(texte or "").lower())
    return "".join(c for c in decompose if not unicodedata.combining(c))


MOTS_CLES_OBJET_SANS_ACCENT = tuple(_sans_accents(mot) for mot in MOTS_CLES_OBJET)
MOTS_CLES_FACTURE_SANS_ACCENT = tuple(_sans_accents(mot) for mot in MOTS_CLES_FACTURE)

#: Mois abrege anglais, seule forme acceptee par la recherche IMAP `SINCE`.
MOIS_IMAP = (
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
)

#: Dossier Gmail contenant tous les mails (factures deja rangees comprises).
DOSSIER_TOUTE_LA_BOITE = "\\All"


def domaine(adresse: str) -> str:
    """Partie apres le @, en minuscules ("" si l'adresse est vide ou invalide)."""
    texte = (adresse or "").strip()
    if "@" not in texte:
        return ""
    return texte.rsplit("@", 1)[-1].lower()


def serveur_imap(adresse: str) -> tuple[str, int] | None:
    """Serveur (hote, port) de la boite, ou None si l'adresse n'est pas reconnue."""
    return SERVEURS_IMAP.get(domaine(adresse))


def est_gmail(adresse: str) -> bool:
    """Vrai pour une adresse Gmail (le serveur accepte la recherche avancee)."""
    return domaine(adresse) in ("gmail.com", "googlemail.com")


def nom_boite(adresse: str) -> str:
    """« Gmail », « Orange »..., ou "" si l'adresse n'est pas reconnue."""
    return NOMS_BOITES.get(domaine(adresse), "")


def est_configure() -> bool:
    adresse, mot_de_passe = get_gmail_identifiants()
    return bool(adresse and mot_de_passe)


#: Messages deja traites (pour ne pas relire la boite a chaque tri, sans
#: jamais marquer les mails comme lus).
FICHIER_VUS = DATA_DIR / "gmail_vus.json"

#: Nombre maximal de mails deja lus examines pour la liste des mails avec un
#: PDF non retenu.
LIMITE_IGNORES = 20


def chemin_mails_ignores() -> Path:
    """Fichier des mails avec PDF non retenus, range a cote de `FICHIER_VUS`."""
    return Path(FICHIER_VUS).parent / "gmail_mails_ignores.json"


def chemin_curseurs_ignores() -> Path:
    """Curseurs des mails lus (un UID par boite), ranges a cote de `FICHIER_VUS`."""
    return Path(FICHIER_VUS).parent / "gmail_mails_ignores_curseurs.json"


def lister_mails_ignores() -> list[dict[str, Any]]:
    """Mails avec un PDF non retenu par la recherche automatique."""
    return mails_ignores.lister_public(chemin_mails_ignores())


def trouver_mail_ignore(cle: str) -> dict[str, Any] | None:
    """Entree complete (identifiant interne compris) d'un mail non retenu."""
    return mails_ignores.trouver(chemin_mails_ignores(), str(cle or "").strip())


@dataclass
class _Vus:
    """Petit ensemble persistant d'identifiants de messages deja traites."""

    chemin: Path = FICHIER_VUS
    identifiants: set[str] = field(default_factory=set)

    def charger(self) -> "_Vus":
        try:
            with self.chemin.open("r", encoding="utf-8") as flux:
                contenu = json.load(flux)
            if isinstance(contenu, list):
                self.identifiants = {str(valeur) for valeur in contenu}
        except (FileNotFoundError, json.JSONDecodeError, OSError):
            self.identifiants = set()
        return self

    def __contains__(self, identifiant: str) -> bool:
        return identifiant in self.identifiants

    def ajouter(self, identifiant: str) -> None:
        self.identifiants.add(identifiant)

    def enregistrer(self) -> None:
        # On ne garde que les derniers, pour que le fichier reste petit.
        recents = sorted(self.identifiants)[-5000:]
        self.chemin.parent.mkdir(parents=True, exist_ok=True)
        provisoire = self.chemin.with_name(self.chemin.name + ".tmp")
        try:
            # Ecriture en deux temps : une coupure de courant ne laisse pas un
            # fichier a moitie ecrit (tous les mails seraient alors retelecharges).
            with provisoire.open("w", encoding="utf-8") as flux:
                json.dump(recents, flux, ensure_ascii=False)
            provisoire.replace(self.chemin)
        except OSError:
            logger.debug("Impossible d'enregistrer les messages vus", exc_info=True)


def _erreur_imap_passagere(exc: Exception) -> bool:
    """Vrai si l'incident IMAP merite une nouvelle tentative.

    Un refus d'identifiants (IMAP4.error) ne doit pas etre retente : il
    resterait refuse. Les coupures reseau, delais depasses et serveurs
    momentanement indisponibles, eux, peuvent reussir au deuxieme essai.
    """
    if isinstance(exc, (imaplib.IMAP4.abort, TimeoutError, OSError)):
        return True
    texte = str(exc).lower()
    return any(
        motif in texte
        for motif in (
            "timeout",
            "timed out",
            "temporarily",
            "try again",
            "unavailable",
            "connection reset",
            "connection aborted",
            "too many",
        )
    )


def _fermer_client(client: imaplib.IMAP4_SSL) -> None:
    """Ferme une connexion sans masquer l'erreur d'origine."""
    try:
        client.logout()
    except Exception:
        pass


def _fermer_session(client: imaplib.IMAP4_SSL) -> None:
    """Ferme la boite ouverte puis la connexion, sans masquer l'erreur d'origine."""
    for action in ("close", "logout"):
        try:
            getattr(client, action)()
        except Exception:
            pass


def _parametres_imap(
    adresse: str, mot_de_passe: str
) -> tuple[str, int, str, bool, str] | None:
    """Serveur et identifiants nettoyes de la boite, ou None si non reconnue."""
    if est_gmail(adresse):
        mot_de_passe = "".join((mot_de_passe or "").split())
    serveur = serveur_imap(adresse)
    if serveur is None:
        return None
    hote, port = serveur
    return hote, port, mot_de_passe, est_gmail(adresse), nom_boite(adresse)


def _refus_connexion(adresse: str, nom: str) -> str:
    """Message lisible quand le serveur refuse les identifiants."""
    if est_gmail(adresse):
        return (
            "Gmail a refusé la connexion. Vérifiez l'adresse et surtout le mot de "
            "passe d'application (les 16 lettres), qui n'est pas votre mot de passe "
            "habituel."
        )
    return (
        f"{nom} a refusé la connexion. Vérifiez l'adresse et le mot de passe dédié "
        "créé pour la messagerie, puis assurez-vous que les accès IMAP sont activés "
        "dans les paramètres de votre boîte Mail Orange."
    )


def _connecter_imap(
    hote: str,
    port: int,
    adresse: str,
    mot_de_passe: str,
    nom: str,
    *,
    gmail: bool,
    verification: bool = False,
) -> imaplib.IMAP4_SSL:
    """Ouvre une session IMAP avec delai maximal et nouvelles tentatives.

    Seuls les incidents passagers sont retentes. Un mot de passe refuse echoue
    tout de suite, avec le message qui explique comment le corriger.
    """
    derniere: Exception | None = None
    for tentative in range(1, TENTATIVES_IMAP + 1):
        client: imaplib.IMAP4_SSL | None = None
        try:
            client = imaplib.IMAP4_SSL(
                hote,
                port,
                timeout=DELAI_IMAP_SECONDES,
                ssl_context=ssl.create_default_context(),
            )
            client.login(adresse, mot_de_passe)
            if verification:
                client.select("INBOX", readonly=True)
            else:
                _ouvrir_boite(client, gmail)
            return client
        except (imaplib.IMAP4.error, OSError) as exc:
            derniere = exc
            if client is not None:
                _fermer_client(client)
            if not _erreur_imap_passagere(exc):
                raise ErreurGmail(_refus_connexion(adresse, nom)) from exc
            if tentative >= TENTATIVES_IMAP:
                break
            delai = DELAIS_RETENTATIVE_IMAP[tentative - 1]
            logger.warning(
                "Connexion %s indisponible (tentative %d/%d) : nouvel essai dans %.1f s (%s).",
                nom,
                tentative,
                TENTATIVES_IMAP,
                delai,
                exc,
            )
            time.sleep(delai)
    raise ErreurGmail(
        f"Pas de connexion à Internet pour le moment : {nom} n'a pas répondu "
        f"après {TENTATIVES_IMAP} tentatives. Réessayez plus tard."
    ) from derniere


def verifier_connexion(adresse: str, mot_de_passe: str) -> tuple[bool, str]:
    """Essaie reellement la connexion de la boite (ouverture puis fermeture).

    Rien n'est lu, rien n'est marque : la boite est simplement ouverte puis
    refermee, pour verifier que l'adresse et le mot de passe sont les bons
    avant de les memoriser. Le serveur depend du domaine de l'adresse
    (Gmail, Orange ou Wanadoo).

    Returns:
        (vrai si la connexion a reussi, message lisible par l'utilisateur).
    """
    adresse = (adresse or "").strip()
    mot_de_passe = (mot_de_passe or "").strip()
    if not adresse or not mot_de_passe:
        return False, "Renseignez votre adresse e-mail et son mot de passe."
    if "@" not in adresse:
        return False, "L'adresse e-mail semble incomplète : elle doit contenir un @."

    serveur = serveur_imap(adresse)
    if serveur is None:
        return False, (
            "Cette adresse n'est pas encore reconnue. Utilisez une adresse Gmail, "
            "Orange ou Wanadoo — ou déposez simplement vos PDF dans le logiciel."
        )
    hote, port = serveur
    nom = nom_boite(adresse)
    # Un mot de passe d'application Gmail s'ecrit en groupes de quatre lettres :
    # les espaces ne font pas partie du mot de passe.
    if est_gmail(adresse):
        mot_de_passe = "".join(mot_de_passe.split())

    client: imaplib.IMAP4_SSL | None = None
    try:
        client = _connecter_imap(
            hote,
            port,
            adresse,
            mot_de_passe,
            nom,
            gmail=est_gmail(adresse),
            verification=True,
        )
        return True, f"Votre boîte {nom} est connectée."
    except ErreurGmail as exc:
        return False, str(exc)
    finally:
        if client is not None:
            _fermer_client(client)


def _decoder(valeur: str | None) -> str:
    if not valeur:
        return ""
    morceaux = []
    for texte, encodage in decode_header(valeur):
        if isinstance(texte, bytes):
            try:
                morceaux.append(texte.decode(encodage or "utf-8", errors="replace"))
            except LookupError:
                morceaux.append(texte.decode("utf-8", errors="replace"))
        else:
            morceaux.append(texte)
    return " ".join(morceaux)


def _nom_fichier_sur(nom: str) -> str:
    nom = Path(nom).name
    nom = re.sub(r"[^\w\-. ]", "_", nom, flags=re.UNICODE)
    nom = re.sub(r"\s+", "_", nom).strip("._") or "piece_jointe.pdf"
    if len(nom) > LONGUEUR_NOM_FICHIER:
        chemin = Path(nom)
        suffixe = chemin.suffix[:10]
        nom = chemin.stem[: LONGUEUR_NOM_FICHIER - len(suffixe)].strip("._") + suffixe
    return nom


def _message_id_depuis_entete(entete_brut: object) -> str:
    """Message-ID extrait d'un en-tete brut (vide s'il est absent)."""
    entete = (
        entete_brut.decode("utf-8", errors="replace")
        if isinstance(entete_brut, bytes)
        else str(entete_brut)
    )
    trouve = re.search(r"Message-ID:\s*(<[^>]+>)", entete, re.IGNORECASE)
    return trouve.group(1).strip() if trouve else ""


def _rechercher_imap(
    client: imaplib.IMAP4_SSL, criteres: tuple[str, ...], *, par_uid: bool
) -> tuple[str, list[Any]]:
    """Recherche IMAP par vrais UID (Gmail) ou par numeros de sequence."""
    if par_uid:
        return client.uid("search", *criteres)
    return client.search(None, *criteres)


def _recuperer_imap(
    client: imaplib.IMAP4_SSL, uid: bytes, specification: str, *, par_uid: bool
) -> tuple[str, list[Any]]:
    """FETCH IMAP par vrai UID (Gmail) ou par numero de sequence."""
    if par_uid:
        return client.uid("fetch", uid.decode("ascii", errors="replace"), specification)
    return client.fetch(uid, specification)  # type: ignore[arg-type]


def _identifiant_message(
    client: imaplib.IMAP4_SSL, uid: bytes, *, par_uid: bool = False
) -> str:
    """Message-ID d'un mail, sans telecharger son contenu.

    Permet d'ecarter les mails deja traites sans rapatrier leurs pieces
    jointes : une boite Orange avec beaucoup de mails non lus reste ainsi
    parcourue en entier, au lieu de relire toujours les memes 400 messages.
    Chez Gmail, `uid` est un vrai UID IMAP (`par_uid=True`) : la lecture ne
    depend pas des numeros de sequence, qui changent quand un mail est supprime.
    """
    try:
        statut, brut = _recuperer_imap(
            client,
            uid,
            "(BODY.PEEK[HEADER.FIELDS (MESSAGE-ID)])",
            par_uid=par_uid,
        )
    except imaplib.IMAP4.error:
        return ""
    if statut != "OK" or not brut or not isinstance(brut[0], tuple):
        return ""
    return _message_id_depuis_entete(brut[0][1])


#: Nombre de mails dont les en-tetes sont demandes en une commande IMAP.
LOT_ENTETES = 100


def _identifiants_messages(
    client: imaplib.IMAP4_SSL, uids: list[bytes], *, par_uid: bool = False
) -> dict[bytes, str]:
    """Message-ID de plusieurs mails, par lots, sans leur contenu.

    Un seul aller-retour IMAP par lot remplace une requete par mail : la
    recherche reste rapide meme avec des centaines de mails non lus. Avec
    `par_uid=True`, la commande `UID FETCH` renvoie le numero de sequence puis
    `UID <n>` : c'est ce vrai UID qui sert de cle.
    """
    resultat: dict[bytes, str] = {}
    specification = "(BODY.PEEK[HEADER.FIELDS (MESSAGE-ID)])"
    for debut in range(0, len(uids), LOT_ENTETES):
        lot = uids[debut : debut + LOT_ENTETES]
        if len(lot) == 1:
            resultat[lot[0]] = _identifiant_message(client, lot[0], par_uid=par_uid)
            continue
        ensemble = b",".join(lot)
        try:
            statut, brut = _recuperer_imap(
                client, ensemble, specification, par_uid=par_uid
            )
        except imaplib.IMAP4.error:
            statut, brut = "NOK", []
        if statut != "OK" or not brut:
            for uid in lot:
                resultat[uid] = _identifiant_message(client, uid, par_uid=par_uid)
            continue
        for element in brut:
            if not isinstance(element, tuple) or len(element) < 2:
                continue
            prefixe, contenu = element[0], element[1]
            if isinstance(prefixe, bytes):
                texte = prefixe.decode("utf-8", errors="replace")
            else:
                texte = str(prefixe or "")
            if par_uid:
                trouve_uid = re.search(r"\bUID\s+(\d+)\b", texte, re.IGNORECASE)
                uid = trouve_uid.group(1).encode("ascii") if trouve_uid else b""
            else:
                trouve_seq = re.match(r"\s*(\d+)\s", texte)
                uid = trouve_seq.group(1).encode("ascii") if trouve_seq else b""
            if uid in lot:
                resultat[uid] = _message_id_depuis_entete(contenu)
        # Un serveur qui repond partiellement est complete mail par mail.
        for uid in lot:
            if uid not in resultat:
                resultat[uid] = _identifiant_message(client, uid, par_uid=par_uid)
    return resultat


def _chemin_libre(dossier: Path, nom: str) -> Path:
    """Evite d'ecraser un fichier deja present dans entree_factures/."""
    candidat = dossier / nom
    if not candidat.exists():
        return candidat
    base, suffixe = candidat.stem, candidat.suffix
    index = 1
    while True:
        nouveau = dossier / f"{base}__{index}{suffixe}"
        if not nouveau.exists():
            return nouveau
        index += 1


def _pieces_jointes_pdf(message: Message) -> list[tuple[str, bytes]]:
    resultat: list[tuple[str, bytes]] = []
    for partie in message.walk():
        if partie.get_content_maintype() == "multipart":
            continue
        nom = _decoder(partie.get_filename()) if partie.get_filename() else ""
        type_contenu = (partie.get_content_type() or "").lower()
        if type_contenu != "application/pdf" and not nom.lower().endswith(".pdf"):
            continue
        try:
            charge = partie.get_payload(decode=True)
        except Exception as exc:  # pragma: no cover - defensive
            logger.warning("Piece jointe illisible (%s) : %s", nom, exc)
            continue
        if not isinstance(charge, bytes) or not charge.startswith(b"%PDF"):
            continue
        if len(charge) > TAILLE_MAX_OCTETS:
            logger.warning("Piece jointe ignoree (trop volumineuse) : %s", nom)
            continue
        resultat.append((_nom_fichier_sur(nom or "piece_jointe.pdf"), charge))
    return resultat


def _date_mail(message: Message) -> str:
    """Date du mail au format AAAA-MM-JJ (vide si l'en-tete est illisible)."""
    try:
        return parsedate_to_datetime(message.get("Date") or "").strftime("%Y-%m-%d")
    except (TypeError, ValueError, OverflowError):
        return ""


def _identifiant_secours(uid: bytes) -> str:
    """Identifiant local d'un mail quand son en-tete Message-ID manque."""
    return f"uid:{uid!r}"


def _enregistrer_mail_ignore(
    message: Message,
    identifiant: str,
    uid: bytes,
    pieces: list[tuple[str, bytes]],
    boite: str,
    raison: str,
) -> bool:
    """Ajoute un mail avec PDF a la liste ; vrai si l'ecriture a reussi."""
    sujet = " ".join(_decoder(message.get("Subject")).split())
    expediteur = " ".join(_decoder(message.get("From")).split())
    entree = {
        "cle": mails_ignores.cle_mail("gmail", identifiant),
        "fournisseur": "gmail",
        "message_id": identifiant,
        "uid": uid.decode("ascii", errors="replace"),
        "boite": boite,
        "objet": sujet,
        "expediteur": expediteur,
        "date": _date_mail(message),
        "pieces": [nom for nom, _ in pieces],
        "raison": raison,
    }
    if mails_ignores.ajouter(chemin_mails_ignores(), entree) is None:
        return False
    logger.info(
        "Mail avec PDF non retenu (%s) : %s", boite, sujet or "(sans objet)"
    )
    return True


def _nettoyer_lignes(texte: str) -> str:
    """Supprime les lignes vides et les espaces multiples d'un texte de mail."""
    lignes: list[str] = []
    for ligne in str(texte or "").replace("\r", "\n").split("\n"):
        ligne = re.sub(r"[ \u00a0\u202f\u2009\t]+", " ", ligne).strip()
        if ligne:
            lignes.append(ligne)
    return "\n".join(lignes)


class _HtmlEnTexte(HTMLParser):
    """Transforme le corps HTML d'un mail en texte lisible.

    Les tableaux sont conserves ligne par ligne : les montants restent donc
    a cote de leur libelle, comme sur le mail d'origine.
    """

    #: Balises qui commencent une nouvelle ligne.
    _SAUTS = {
        "p", "div", "tr", "li", "table", "blockquote", "section",
        "article", "header", "footer", "ul", "ol",
        "h1", "h2", "h3", "h4", "h5", "h6",
    }

    #: Contenu jamais affiche (styles, scripts, entete du document).
    _IGNORES = {"style", "script", "head", "title"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self._morceaux: list[str] = []
        self._ignorer = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag in self._IGNORES:
            self._ignorer += 1
        elif tag == "br":
            self._morceaux.append("\n")
        elif tag in self._SAUTS:
            self._morceaux.append("\n")
        elif tag in ("td", "th"):
            self._morceaux.append("  ")

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag == "br":
            self._morceaux.append("\n")

    def handle_endtag(self, tag: str) -> None:
        if tag in self._IGNORES:
            self._ignorer = max(0, self._ignorer - 1)
        elif tag in self._SAUTS:
            self._morceaux.append("\n")

    def handle_data(self, data: str) -> None:
        if not self._ignorer:
            self._morceaux.append(data)

    def texte(self) -> str:
        return "".join(self._morceaux)


def _html_en_texte(html: str) -> str:
    """Texte lisible d'un corps HTML (repli simple si le HTML est casse)."""
    analyseur = _HtmlEnTexte()
    try:
        analyseur.feed(html)
        analyseur.close()
        return _nettoyer_lignes(analyseur.texte())
    except Exception:  # pragma: no cover - defensive
        return _nettoyer_lignes(re.sub(r"<[^>]+>", " ", html))


#: Balises qui trahissent un corps « texte » contenant en fait du HTML
#: (certains expediteurs font cela : les montants restent alors dans les
#: balises et deviennent illisibles).
_MOTIF_BALISE_HTML = re.compile(
    r"</(?:p|div|td|tr|table|li|span|h[1-6]|br|strong|b)\s*>", re.IGNORECASE
)


def _corps_du_mail(message: Message) -> str:
    """Corps du mail en texte lisible, version HTML ou texte.

    Les deux versions sont converties puis la plus complete est retenue : la
    version HTML porte souvent les tableaux de montants absents du texte.
    """
    candidats: list[str] = []
    for partie in message.walk():
        if partie.get_content_maintype() == "multipart":
            continue
        type_contenu = (partie.get_content_type() or "").lower()
        if type_contenu not in ("text/plain", "text/html"):
            continue
        if (partie.get("Content-Disposition") or "").lower().startswith("attachment"):
            continue
        brut = partie.get_payload()
        transfert = (partie.get("Content-Transfer-Encoding") or "").lower()
        if isinstance(brut, str) and transfert in ("", "7bit", "8bit", "binary"):
            # Deja du texte : le decoder une seconde fois abimerait les accents.
            contenu = brut
        else:
            try:
                charge = partie.get_payload(decode=True)
            except Exception:  # encodage declare faux : on garde le texte brut
                charge = None
            if isinstance(charge, bytes):
                encodage = partie.get_content_charset() or "utf-8"
                try:
                    contenu = charge.decode(encodage, errors="replace")
                except LookupError:
                    contenu = charge.decode("utf-8", errors="replace")
            else:
                contenu = brut if isinstance(brut, str) else ""

        if type_contenu == "text/html" or _MOTIF_BALISE_HTML.search(contenu):
            candidats.append(_html_en_texte(contenu))
        else:
            candidats.append(_nettoyer_lignes(contenu))

    return max(candidats, key=len, default="")


#: Un montant en euros : « 2,99 € », « 39.90 EUR », « EUR 12,00 ».
_MOTIF_MONTANT = re.compile(
    r"(\d[\d \u00a0\u202f]*(?:[.,]\d{1,2})?)[ \u00a0\u202f]*(?:€|eur\b|euros?\b)"
    r"|(?:€|eur\b)[ \u00a0\u202f]*(\d[\d \u00a0\u202f]*(?:[.,]\d{1,2})?)",
    re.IGNORECASE,
)


def _evoque_une_facture(*textes: str) -> bool:
    """Vrai si l'un des textes parle de facture, d'avoir ou de recu."""
    contenu = _sans_accents("\n".join(textes))
    return any(mot in contenu for mot in MOTS_CLES_FACTURE_SANS_ACCENT)


def _objet_annonce_une_facture(sujet: str) -> bool:
    """Vrai si l'objet du mail annonce une facture ou un recu."""
    contenu = _sans_accents(sujet)
    return any(mot in contenu for mot in MOTS_CLES_OBJET_SANS_ACCENT)


def _montants_du_texte(texte: str) -> list[float]:
    """Tous les montants en euros trouves dans un texte."""
    montants: list[float] = []
    for trouve in _MOTIF_MONTANT.finditer(texte or ""):
        valeur = trouve.group(1) or trouve.group(2) or ""
        valeur = re.sub(r"[ \u00a0\u202f]", "", valeur).replace(",", ".")
        try:
            montants.append(float(valeur))
        except ValueError:
            continue
    return montants


def _contient_un_montant(texte: str) -> bool:
    """Vrai si le texte comporte un montant en euros superieur a zero."""
    return any(montant > 0 for montant in _montants_du_texte(texte))


def _ressemble_a_une_facture(message: Message) -> bool:
    """Filtre souple : objet ou corps du mail evoquant une facture.

    Le corps HTML est lu comme le texte brut : beaucoup de fournisseurs
    n'envoient qu'une version HTML, la facture dans le message.
    """
    sujet = _decoder(message.get("Subject"))
    return _evoque_une_facture(sujet, _corps_du_mail(message))


#: Largeur (en caracteres) d'une ligne du PDF reconstitue.
LARGEUR_LIGNE_PDF = 100

#: Nombre maximal de lignes reprises depuis le corps d'un mail.
LIGNES_MAX_PDF = 1200


def _couper_lignes(texte: str, largeur: int = LARGEUR_LIGNE_PDF) -> list[str]:
    """Decoupe un texte en lignes d'au plus `largeur` caracteres."""
    if len(texte) <= largeur:
        return [texte]
    lignes: list[str] = []
    reste = texte
    while len(reste) > largeur:
        coupe = reste.rfind(" ", 0, largeur + 1)
        if coupe <= 0:
            coupe = largeur
        lignes.append(reste[:coupe].rstrip())
        reste = reste[coupe:].lstrip()
    if reste:
        lignes.append(reste)
    return lignes


def _echapper_pdf(texte: str) -> str:
    """Rend un texte sur pour une chaine PDF (parentheses et antislash)."""
    propre = "".join(c for c in texte if c.isprintable())
    return propre.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def _pdf_depuis_lignes(lignes: list[tuple[str, bool]]) -> bytes:
    """Fabrique un petit PDF A4 (Helvetica) a partir de lignes de texte.

    Aucune bibliotheque externe : le PDF est ecrit directement, ce qui permet
    de traiter une facture recue dans le corps d'un mail comme n'importe quel
    autre PDF (meme circuit, meme lecture, meme classement).
    """
    commandes: list[str] = []
    pages: list[list[str]] = []
    y = 800.0
    for texte, gras in lignes:
        police = "F2" if gras else "F1"
        taille = 11.0 if gras else 9.5
        interligne = 15.0 if gras else 12.0
        for morceau in _couper_lignes(texte, 92 if gras else LARGEUR_LIGNE_PDF):
            if y < 60.0:
                pages.append(commandes)
                commandes = []
                y = 800.0
            if morceau:
                commandes.append(
                    f"BT /{police} {taille} Tf 50 {y:.1f} Td ({_echapper_pdf(morceau)}) Tj ET"
                )
            y -= interligne
    pages.append(commandes)

    objets: dict[int, bytes] = {
        1: b"<< /Type /Catalog /Pages 2 0 R >>",
        3: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
        4: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>",
    }
    enfants = " ".join(f"{5 + 2 * index} 0 R" for index in range(len(pages)))
    objets[2] = f"<< /Type /Pages /Kids [{enfants}] /Count {len(pages)} >>".encode("ascii")
    for index, contenu in enumerate(pages):
        numero_page = 5 + 2 * index
        numero_flux = numero_page + 1
        objets[numero_page] = (
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] "
            "/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> "
            f"/Contents {numero_flux} 0 R >>"
        ).encode("ascii")
        donnees = "\n".join(contenu).encode("cp1252", errors="replace")
        objets[numero_flux] = (
            b"<< /Length " + str(len(donnees)).encode("ascii") + b" >>\nstream\n"
            + donnees + b"\nendstream"
        )

    sortie = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    positions: dict[int, int] = {}
    for numero in sorted(objets):
        positions[numero] = len(sortie)
        sortie += f"{numero} 0 obj\n".encode("ascii") + objets[numero] + b"\nendobj\n"
    debut_xref = len(sortie)
    total = max(objets) + 1
    sortie += f"xref\n0 {total}\n0000000000 65535 f \n".encode("ascii")
    for numero in range(1, total):
        sortie += f"{positions[numero]:010d} 00000 n \n".encode("ascii")
    sortie += (
        f"trailer\n<< /Size {total} /Root 1 0 R >>\nstartxref\n{debut_xref}\n%%EOF\n"
    ).encode("ascii")
    return bytes(sortie)


def _facture_sans_pdf(message: Message) -> tuple[str, bytes] | None:
    """Met le mail en page si la facture est ecrite dans son corps.

    Returns:
        (nom de fichier, contenu PDF) ou None si le message n'annonce pas une
        facture, ou s'il ne contient aucun montant (simple publicite, rappel
        « votre facture est disponible » sans chiffre...).
    """
    sujet = " ".join(_decoder(message.get("Subject")).split())
    corps = _corps_du_mail(message)
    # Seul l'objet fait foi : un mot de facturation glisse dans le pied de page
    # d'une publicite ne doit pas en faire une facture.
    if not _objet_annonce_une_facture(sujet):
        return None
    montants_sujet = _montants_du_texte(sujet)
    if montants_sujet and all(montant <= 0 for montant in montants_sujet):
        # « 0,00 € - C'EST VOTRE FACTURE ! » : campagne publicitaire, pas une
        # facture. Une vraie facture n'a jamais un total nul dans son objet.
        return None
    if not _contient_un_montant(f"{sujet}\n{corps}"):
        logger.info(
            "Mail evoquant une facture mais sans montant ni piece jointe (ignore) : %s",
            sujet or "(sans objet)",
        )
        return None

    date_iso = ""
    date_lisible = ""
    try:
        recue = parsedate_to_datetime(message.get("Date") or "")
        date_iso = recue.strftime("%Y-%m-%d")
        date_lisible = recue.strftime("%d/%m/%Y")
    except (TypeError, ValueError):
        pass

    expediteur = " ".join(_decoder(message.get("From")).split())
    destinataire = " ".join(_decoder(message.get("To")).split())
    entete = [(sujet or "Facture recue par e-mail", True), ("", False)]
    if expediteur:
        entete.append((f"De : {expediteur}", False))
    if destinataire:
        entete.append((f"A : {destinataire}", False))
    if date_lisible:
        entete.append((f"Date : {date_lisible}", False))
    entete.append(("", False))

    lignes_corps = corps.splitlines()
    if len(lignes_corps) > LIGNES_MAX_PDF:
        lignes_corps = lignes_corps[:LIGNES_MAX_PDF] + ["..."]
        logger.info("Mail tres long : seules les %d premieres lignes sont gardees.", LIGNES_MAX_PDF)

    lignes = entete + [(ligne, False) for ligne in lignes_corps]
    base = _nom_fichier_sur(sujet or "facture_mail")[:80].rstrip("._ ") or "facture_mail"
    if not base.lower().endswith(".pdf"):
        base += ".pdf"
    nom = f"{date_iso}_{base}" if date_iso else base
    return nom, _pdf_depuis_lignes(lignes)


def _dossier_toute_la_boite(client: imaplib.IMAP4_SSL) -> str | None:
    """Nom IMAP du dossier qui contient tous les mails, si le serveur en a un."""
    try:
        statut, dossiers = client.list()
    except imaplib.IMAP4.error:
        return None
    if statut != "OK" or not dossiers:
        return None
    for ligne in dossiers:
        if not isinstance(ligne, bytes):
            continue
        texte = ligne.decode("utf-8", errors="replace")
        if DOSSIER_TOUTE_LA_BOITE not in texte:
            continue
        trouve = re.search(r'\)\s+"[^"]*"\s+(.+)$', texte)
        if trouve:
            return trouve.group(1).strip()
    return None


def _ouvrir_boite(client: imaplib.IMAP4_SSL, gmail: bool = True) -> None:
    """Ouvre la boite entiere en lecture seule (sinon la boite de reception).

    Gmail a un dossier « Tous les messages » qui contient aussi les factures
    deja rangees ; les autres boites sont lues depuis la boite de reception.
    """
    dossier = _dossier_toute_la_boite(client) if gmail else None
    for nom in (dossier, "INBOX"):
        if not nom:
            continue
        try:
            statut, _ = client.select(nom, readonly=True)
        except imaplib.IMAP4.error:
            continue
        if statut == "OK":
            logger.info("Boite mail lue (lecture seule) : %s", nom)
            return
    raise imaplib.IMAP4.error("Aucun dossier lisible dans la boite")


def _date_imap(date_iso: str) -> str:
    """« 2023-09-01 » -> « 01-Sep-2023 », la seule forme lue par `SINCE`."""
    if not date_iso:
        return ""
    return f"{date_iso[8:10]}-{MOIS_IMAP[int(date_iso[5:7]) - 1]}-{date_iso[0:4]}"


def _chercher_mails(
    client: imaplib.IMAP4_SSL, depuis: str = "", gmail: bool = True
) -> tuple[list[bytes], bool]:
    """Identifiants des mails a examiner, et vrai si le serveur a fait le tri.

    Chez Gmail, les identifiants sont de vrais UID IMAP (`UID SEARCH`) ; chez
    les autres boites, ce sont les numeros de sequence renvoyes par `SEARCH`.
    """
    plancher = date_plancher(depuis)
    if gmail:
        apres = f" after:{plancher.replace('-', '/')}" if plancher else ""
        trouves: set[bytes] = set()
        reussi = False
        for requete in (RECHERCHE_GMAIL_PDF, RECHERCHE_GMAIL_FACTURES):
            try:
                statut, donnees = _rechercher_imap(
                    client, (f'(X-GM-RAW "{requete}{apres}")',), par_uid=True
                )
            except imaplib.IMAP4.error as exc:
                logger.debug("Recherche Gmail indisponible (%s) : %s", requete, exc)
                continue
            if statut == "OK":
                trouves.update((donnees[0] or b"").split())
                reussi = True
        if reussi:
            identifiants = sorted(trouves, key=int)
            logger.info(
                "Gmail a trouve %d mail(s) non lu(s) a examiner "
                "(factures, pieces jointes PDF)%s.",
                len(identifiants),
                f" depuis le {plancher}" if plancher else "",
            )
            return identifiants, True
        logger.debug("Recherche avancee indisponible : repli sur les mails non lus.")

    criteres = ["UNSEEN"]
    if plancher:
        criteres.extend(["SINCE", _date_imap(plancher)])
    statut, donnees = _rechercher_imap(client, tuple(criteres), par_uid=gmail)
    if statut != "OK":
        logger.warning("Recherche IMAP impossible (statut %s).", statut)
        raise imaplib.IMAP4.error(f"Recherche impossible (statut {statut})")
    identifiants = (donnees[0] or b"").split()
    logger.info(
        "%d mail(s) non lu(s) a analyser (recherche simple).", len(identifiants)
    )
    return identifiants, False


def _chercher_uids(
    client: imaplib.IMAP4_SSL,
    libelle: str,
    *criteres: str,
    par_uid: bool = False,
) -> list[bytes] | None:
    """Identifiants renvoyes par une recherche ; None si indisponible."""
    try:
        statut, donnees = _rechercher_imap(client, criteres, par_uid=par_uid)
    except imaplib.IMAP4.error as exc:
        logger.debug("Recherche des mails lus indisponible (%s) : %s", libelle, exc)
        return None
    if statut != "OK":
        return None
    return (donnees[0] or b"").split() if donnees else []


def _chercher_mails_ignores(
    client: imaplib.IMAP4_SSL, depuis: str = "", gmail: bool = True
) -> list[bytes]:
    """Identifiants des mails deja lus avec PDF, pour la liste manuelle."""
    plancher = date_plancher(depuis)
    if gmail:
        apres = f" after:{plancher.replace('-', '/')}" if plancher else ""
        requete = f"is:read has:attachment filename:pdf{apres}"
        trouves = _chercher_uids(
            client, requete, f'(X-GM-RAW "{requete}")', par_uid=True
        )
        if trouves is not None:
            return trouves
    criteres = ["SEEN"]
    if plancher:
        criteres.extend(["SINCE", _date_imap(plancher)])
    return _chercher_uids(client, "SEEN", *criteres, par_uid=gmail) or []


def _uid_entier(uid: bytes | str | int) -> int:
    """Valeur numerique d'un UID IMAP (0 s'il n'est pas numerique)."""
    try:
        return int(uid)
    except (TypeError, ValueError):
        return 0


def _uidvalidite(client: imaplib.IMAP4_SSL) -> str:
    """UIDVALIDITY du dossier ouvert ("" si le serveur ne le donne pas)."""
    try:
        _nom, donnees = client.response("UIDVALIDITY")
    except (AttributeError, imaplib.IMAP4.error):
        return ""
    if not donnees:
        return ""
    morceaux = [
        element.decode("ascii", errors="ignore")
        if isinstance(element, bytes)
        else str(element)
        for element in donnees
        if element
    ]
    trouve = re.search(r"\d+", " ".join(morceaux))
    return trouve.group(0) if trouve else ""


#: Suffixe des curseurs en vrais UID IMAP. Les curseurs sans ce suffixe
#: contenaient des numeros de sequence : ils sont convertis a la mise a jour.
VERSION_CURSEUR = "uid"


def _uid_depuis_sequence(client: imaplib.IMAP4_SSL, sequence: int) -> int:
    """UID IMAP du message situe a ce numero de sequence (0 s'il est absent).

    Sert seulement a convertir un ancien curseur (numeros de sequence) en vrai
    UID apres la mise a jour.
    """
    if sequence <= 0:
        return 0
    try:
        statut, brut = client.fetch(str(sequence).encode("ascii"), "(UID)")  # type: ignore[arg-type]
    except imaplib.IMAP4.error:
        return 0
    if statut != "OK" or not brut:
        return 0
    for element in brut:
        # Sans litteral, imaplib renvoie directement des octets
        # (`b"2 (UID 502)"`) ; avec un contenu, un couple (prefixe, contenu).
        if isinstance(element, tuple):
            if not element:
                continue
            prefixe: object = element[0]
        elif element is not None:
            prefixe = element
        else:
            continue
        texte = (
            prefixe.decode("utf-8", errors="replace")
            if isinstance(prefixe, bytes)
            else str(prefixe or "")
        )
        trouve = re.search(r"\bUID\s+(\d+)\b", texte, re.IGNORECASE)
        if trouve:
            return int(trouve.group(1))
    return 0


def _cle_curseur(boite: str, uidvalidite: str = "") -> str:
    """Identifie la boite connectee (adresse, nom lisible, UIDVALIDITY)."""
    adresse, _mot_de_passe = get_gmail_identifiants()
    cle = f"{str(adresse or '').strip().lower()}|{boite}"
    # Si Gmail reinitialise les UID (UIDVALIDITY change), la cle change :
    # l'ancien curseur est ignore et la boite est relue sans risque.
    if uidvalidite:
        cle = f"{cle}|{uidvalidite}"
    # Le suffixe distingue les curseurs en vrais UID des anciens numeros de
    # sequence, qui ne doivent jamais etre compares a des UID.
    return f"{cle}|{VERSION_CURSEUR}"


def _lire_fichier_curseurs() -> dict[str, Any]:
    """Contenu du fichier des curseurs (vide s'il est absent ou illisible)."""
    try:
        with chemin_curseurs_ignores().open("r", encoding="utf-8") as flux:
            donnees = json.load(flux)
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return {}
    return donnees if isinstance(donnees, dict) else {}


def _curseur_migre(
    client: imaplib.IMAP4_SSL, curseurs: dict[str, Any], cle_curseur: str
) -> tuple[int, bool]:
    """Curseur UID repris d'un ancien curseur ou de la liste deja remplie.

    Returns:
        (curseur en vrai UID, vrai si la boite avait deja un repere). Un repere
        absent signifie premiere utilisation de la boite.
    """
    cle_ancienne = cle_curseur.removesuffix(f"|{VERSION_CURSEUR}")
    if cle_ancienne in curseurs:
        sequence = _uid_entier(curseurs.get(cle_ancienne) or 0)
        return _uid_depuis_sequence(client, sequence), True
    if not chemin_curseurs_ignores().exists():
        # Premiere utilisation : les mails deja listes servent de point de
        # depart, pour ne pas reparcourir les anciens mails apres la mise a
        # jour. On ne filtre pas sur `boite` : d'anciennes entrees contiennent
        # un nom de fichier a la place du nom de la boite. Leurs anciens UID
        # sont des numeros de sequence.
        sequence = 0
        for entree in mails_ignores.lister(chemin_mails_ignores()):
            sequence = max(sequence, _uid_entier(str(entree.get("uid") or "")))
        if sequence > 0:
            return _uid_depuis_sequence(client, sequence), True
    return 0, False


def _ecrire_curseur_ignores(cle: str, uid: int) -> None:
    """Memorise l'UID le plus recent examine pour cette boite."""
    chemin = chemin_curseurs_ignores()
    donnees = _lire_fichier_curseurs()
    donnees[cle] = int(uid)
    provisoire = chemin.with_name(chemin.name + ".tmp")
    try:
        chemin.parent.mkdir(parents=True, exist_ok=True)
        with provisoire.open("w", encoding="utf-8") as flux:
            json.dump(donnees, flux, ensure_ascii=False, indent=2)
        try:
            os.chmod(provisoire, 0o600)
        except OSError:
            pass
        provisoire.replace(chemin)
    except OSError:
        logger.warning(
            "Curseur des mails avec PDF non retenus non enregistre", exc_info=True
        )


def _enregistrer_mails_ignores(
    client: imaplib.IMAP4_SSL,
    vus: _Vus,
    deja_examines: set[bytes],
    depuis: str,
    gmail: bool,
    boite: str,
) -> None:
    """Repere les mails deja lus avec un PDF, sans les marquer ni les ouvrir.

    La boite reste en lecture seule. Ces mails sont seulement proposes dans
    la liste des mails avec PDF non retenus : l'utilisateur choisit lui-meme
    de recuperer le fichier. Chez Gmail, la recherche du serveur filtre deja
    les PDF : seuls les mails plus recents que le dernier UID examine sont
    regardes, ce qui garde chaque recherche rapide. Chez Orange, sans filtre
    PDF cote serveur, les mails lus sont examines au fur et a mesure.
    """
    candidats = _chercher_mails_ignores(client, depuis, gmail)
    tries = sorted(candidats, key=_uid_entier, reverse=True)
    cle_curseur = _cle_curseur(boite, _uidvalidite(client)) if gmail else ""
    curseurs = _lire_fichier_curseurs() if gmail else {}
    cle_presente = gmail and cle_curseur in curseurs
    curseur = _uid_entier(curseurs.get(cle_curseur) or 0) if gmail else 0
    curseur_etabli = cle_presente
    if gmail and not curseur_etabli:
        curseur, curseur_etabli = _curseur_migre(client, curseurs, cle_curseur)
    plus_recent = max((_uid_entier(uid) for uid in tries), default=0)
    restants = LIMITE_IGNORES
    echec = False
    arret_limite = False
    for uid in tries:
        valeur = _uid_entier(uid)
        if gmail and valeur and valeur <= curseur:
            break
        if restants <= 0:
            # D'autres mails plus recents restent a examiner : le curseur ne
            # doit pas avancer, sinon ils seraient perdus pour toujours.
            arret_limite = True
            break
        if uid in deja_examines:
            continue
        identifiant = _identifiant_message(client, uid, par_uid=gmail)
        if identifiant and identifiant in vus:
            continue
        if not identifiant and _identifiant_secours(uid) in vus:
            continue
        restants -= 1
        try:
            statut, brut = _recuperer_imap(client, uid, "(RFC822)", par_uid=gmail)
        except imaplib.IMAP4.error as exc:
            logger.debug("Mail lu illisible (uid %s) : %s", uid, exc)
            continue
        if statut != "OK" or not brut or not isinstance(brut[0], tuple):
            continue
        message = email.message_from_bytes(brut[0][1])
        identifiant = (
            identifiant
            or str(message.get("Message-ID") or "").strip()
            or _identifiant_secours(uid)
        )
        if identifiant in vus:
            continue
        pieces = _pieces_jointes_pdf(message)
        if not pieces:
            vus.ajouter(identifiant)
            continue
        if not _enregistrer_mail_ignore(
            message,
            identifiant,
            uid,
            pieces,
            boite,
            "Mail déjà lu (non récupéré automatiquement)",
        ):
            logger.warning(
                "Liste des mails avec PDF non retenus non enregistrée : "
                "le mail sera réexaminé à la prochaine recherche."
            )
            echec = True
            break
        vus.ajouter(identifiant)
    if gmail and not echec:
        # Une boite sans curseur connu part des 20 mails lus les plus recents :
        # les plus anciens ne sont pas repris aux recherches suivantes. Avec un
        # curseur deja etabli, une limite atteinte sur de nouveaux mails garde
        # le curseur en place pour reprendre les mails restants au tour suivant.
        if arret_limite and curseur_etabli:
            nouveau = curseur
        else:
            nouveau = max(curseur, plus_recent)
        if nouveau != curseur or not cle_presente:
            _ecrire_curseur_ignores(cle_curseur, nouveau)


def recuperer_factures(
    dossier_destination: Path | None = None,
    limite: int = LIMITE_DEFAUT,
    depuis: str = "",
) -> list[Path]:
    """Telecharge les PDF de factures des mails non encore traites.

    Un mail qui annonce une facture sans aucune piece jointe est lui-meme
    converti en PDF (voir `_facture_sans_pdf`).

    `depuis` limite la recherche aux mails recus a partir de ce mois
    ("2023-09" pour septembre 2023) ; vide = toute la boite.

    La boite est ouverte en lecture seule et aucune commande d'ecriture n'est
    envoyee au serveur : les messages restent strictement intacts (jamais
    marques comme lus, jamais deplaces ni supprimes) et leur identifiant est
    simplement retenu localement pour ne pas les relire ensuite.

    Returns:
        La liste des fichiers reellement ecrits dans `entree_factures/`.
    """
    destination = dossier_destination or ENTREE_DIR
    destination.mkdir(parents=True, exist_ok=True)

    if not est_configure():
        logger.info(
            "Aucune boite mail connectee : depot manuel des PDF dans %s.",
            destination,
        )
        return []

    adresse, mot_de_passe = get_gmail_identifiants()
    parametres = _parametres_imap(adresse, mot_de_passe)
    if parametres is None:
        logger.warning(
            "Boite non reconnue (%s) : depot manuel des PDF dans %s.",
            adresse,
            destination,
        )
        return []
    hote, port, mot_de_passe, gmail, nom = parametres
    ecrits: list[Path] = []
    vus = _Vus(FICHIER_VUS).charger()
    client: imaplib.IMAP4_SSL | None = None

    connecte = False
    try:
        logger.info("Connexion IMAP a %s:%s en tant que %s", hote, port, adresse)
        client = _connecter_imap(
            hote, port, adresse, mot_de_passe, nom, gmail=gmail
        )
        connecte = True

        identifiants, gmail_a_trie = _chercher_mails(client, depuis, gmail)
        entetes = _identifiants_messages(client, identifiants, par_uid=gmail)

        examines = 0
        deja_examines: set[bytes] = set()
        for uid in identifiants:
            if examines >= limite:
                break
            deja_examines.add(uid)
            # Identifiant lu dans l'en-tete seul : les mails deja traites ne
            # sont pas rapatries une seconde fois et ne consomment pas le
            # quota de mails examines (sinon les plus anciens seraient perdus).
            identifiant = entetes.get(uid, "")
            if identifiant and identifiant in vus:
                continue
            statut, brut = _recuperer_imap(client, uid, "(RFC822)", par_uid=gmail)
            if statut != "OK" or not brut or not isinstance(brut[0], tuple):
                continue
            message = email.message_from_bytes(brut[0][1])
            identifiant = (
                identifiant
                or str(message.get("Message-ID") or "").strip()
                or _identifiant_secours(uid)
            )
            if identifiant in vus:
                continue
            examines += 1
            # Toute piece jointe PDF est recuperee, meme si l'objet du mail ne
            # parle pas de facture : beaucoup de fournisseurs ecrivent
            # « Votre commande » ou « Votre paiement ». Le filtre sur les mots
            # ne sert qu'aux mails sans piece jointe (facture dans le corps).
            pieces = _pieces_jointes_pdf(message)
            if not pieces:
                if not gmail_a_trie and not _ressemble_a_une_facture(message):
                    vus.ajouter(identifiant)
                    continue
                # Facture ecrite dans le corps du message (Apple, Google,
                # abonnements...) : elle est mise en page en PDF pour suivre
                # exactement le meme circuit que les autres factures.
                reconstituee = _facture_sans_pdf(message)
                if reconstituee is None:
                    vus.ajouter(identifiant)
                    continue
                pieces = [reconstituee]
                logger.info(
                    "Facture sans piece jointe : mise en page du mail en PDF (%s).",
                    reconstituee[0],
                )
            echec = False
            for nom, contenu in pieces:
                try:
                    chemin = _chemin_libre(destination, nom)
                    chemin.write_bytes(contenu)
                except OSError as exc:
                    # Un seul fichier illisible ne doit pas arreter la collecte
                    # des autres factures (disque plein, dossier protege...).
                    logger.warning(
                        "PDF ignore, impossible a enregistrer (%s) : %s", nom, exc
                    )
                    echec = True
                    continue
                ecrits.append(chemin)
                logger.info("PDF recupere : %s", chemin.name)
            # Un enregistrement en echec sera retente au prochain tri.
            if not echec:
                vus.ajouter(identifiant)

        # Les mails deja lus avec un PDF ne sont pas recuperes tout seuls :
        # ils sont seulement listes pour une recuperation manuelle.
        if limite > 0:
            try:
                _enregistrer_mails_ignores(
                    client,
                    vus,
                    deja_examines,
                    depuis,
                    gmail,
                    nom,
                )
            except (imaplib.IMAP4.error, OSError) as exc:
                logger.warning(
                    "Liste des mails avec PDF non retenus indisponible : %s", exc
                )

    except imaplib.IMAP4.error as exc:
        logger.error("Erreur IMAP (identifiants ou acces refuse) : %s", exc)
        if connecte:
            raise ErreurGmail(
                "La connexion à la boîte s'est interrompue pendant la lecture. "
                "Les factures déjà récupérées sont conservées ; réessayez plus tard."
            ) from exc
        raise ErreurGmail(_refus_connexion(adresse, nom)) from exc
    except OSError as exc:
        logger.error("Erreur reseau IMAP : %s", exc)
        if connecte:
            raise ErreurGmail(
                "La connexion à Internet s'est interrompue pendant la lecture. "
                "Les factures déjà récupérées sont conservées ; réessayez plus tard."
            ) from exc
        raise ErreurGmail(
            "Pas de connexion à Internet pour le moment. Réessayez plus tard."
        ) from exc
    finally:
        vus.enregistrer()
        if client is not None:
            _fermer_session(client)

    logger.info("%d PDF recupere(s) depuis la boite mail.", len(ecrits))
    return ecrits


def _message_depuis_uid(
    client: imaplib.IMAP4_SSL, uid: bytes, *, par_uid: bool = False
) -> Message | None:
    try:
        statut, brut = _recuperer_imap(client, uid, "(RFC822)", par_uid=par_uid)
    except imaplib.IMAP4.error:
        return None
    if statut != "OK" or not brut or not isinstance(brut[0], tuple):
        return None
    contenu = brut[0][1]
    if not isinstance(contenu, (bytes, bytearray)) or not contenu:
        return None
    return email.message_from_bytes(bytes(contenu))


def _chercher_par_message_id(
    client: imaplib.IMAP4_SSL, message_id: str, *, par_uid: bool = False
) -> list[bytes]:
    """Retrouve un mail par son en-tete Message-ID (lecture seule)."""
    for brute in dict.fromkeys((message_id, message_id.strip("<>"))):
        # Un en-tete abime ne doit pas casser la syntaxe de la recherche IMAP.
        valeur = "".join(c for c in brute if c not in '\r\n"').strip()
        if not valeur:
            continue
        try:
            statut, donnees = _rechercher_imap(
                client,
                ("HEADER", "Message-ID", f'"{valeur}"'),
                par_uid=par_uid,
            )
        except imaplib.IMAP4.error:
            return []
        if statut == "OK" and donnees:
            identifiants = (donnees[0] or b"").split()
            if identifiants:
                return identifiants
    return []


def _retrouver_message_ignore(
    client: imaplib.IMAP4_SSL, entree: dict[str, Any], *, par_uid: bool = False
) -> Message | None:
    """Retrouve le mail d'une entree de la liste, par Message-ID puis par UID."""
    message_id = str(entree.get("message_id") or "").strip()
    uid = str(entree.get("uid") or "").strip()
    if message_id and not message_id.startswith("uid:"):
        for candidat in _chercher_par_message_id(client, message_id, par_uid=par_uid):
            message = _message_depuis_uid(client, candidat, par_uid=par_uid)
            if message is None:
                continue
            trouve = str(message.get("Message-ID") or "").strip()
            if trouve and trouve != message_id:
                continue
            return message
    if uid:
        message = _message_depuis_uid(
            client, uid.encode("ascii", errors="ignore"), par_uid=par_uid
        )
        if message is not None:
            trouve = str(message.get("Message-ID") or "").strip()
            if message_id.startswith("uid:") or not trouve or trouve == message_id:
                return message
    return None


def recuperer_mail_ignore(
    cle: str, dossier_destination: Path | None = None
) -> list[Path]:
    """Recupere a la demande les PDF d'un mail de la liste, en lecture seule.

    Le mail n'est ni marque comme lu, ni deplace, ni modifie : seule la
    commande de lecture `FETCH` est envoyee. L'entree est retiree de la liste
    seulement quand tous ses PDF sont enregistres dans `entree_factures/`.
    """
    entree = trouver_mail_ignore(cle)
    if entree is None:
        raise ErreurGmail("Ce mail n'est plus dans la liste.")
    if not est_configure():
        raise ErreurGmail(
            "Aucune boîte mail n'est connectée. Connectez une boîte dans "
            "« Mes boîtes » pour récupérer ce PDF."
        )
    adresse, mot_de_passe = get_gmail_identifiants()
    parametres = _parametres_imap(adresse, mot_de_passe)
    if parametres is None:
        raise ErreurGmail("Cette boîte mail n'est pas reconnue.")
    hote, port, mot_de_passe, gmail, nom = parametres
    destination = Path(dossier_destination or ENTREE_DIR)
    try:
        destination.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise ErreurGmail("Le dossier d'arrivée n'est pas accessible.") from exc

    ecrits: list[Path] = []
    client: imaplib.IMAP4_SSL | None = None
    try:
        client = _connecter_imap(hote, port, adresse, mot_de_passe, nom, gmail=gmail)
        message = _retrouver_message_ignore(client, entree, par_uid=gmail)
        if message is None:
            raise ErreurGmail(
                "Ce mail est introuvable dans la boîte. Il a peut-être été supprimé ou déplacé."
            )
        pieces = _pieces_jointes_pdf(message)
        if not pieces:
            raise ErreurGmail("Ce mail ne contient plus de PDF lisible.")
        for nom_piece, contenu in pieces:
            chemin = _chemin_libre(destination, nom_piece)
            try:
                chemin.write_bytes(contenu)
            except OSError as exc:
                raise ErreurGmail(
                    "Le PDF n'a pas pu être enregistré dans le dossier d'arrivée."
                ) from exc
            ecrits.append(chemin)
            logger.info("PDF récupéré à la main depuis %s : %s", nom, chemin.name)
    except imaplib.IMAP4.error as exc:
        logger.error("Erreur IMAP pendant la récupération d'un PDF : %s", exc)
        raise ErreurGmail(
            "La connexion à la boîte a échoué pendant la récupération du PDF. Réessayez plus tard."
        ) from exc
    except OSError as exc:
        logger.error("Erreur réseau pendant la récupération d'un PDF : %s", exc)
        raise ErreurGmail(
            "La connexion à Internet s'est interrompue pendant la récupération du PDF. Réessayez plus tard."
        ) from exc
    finally:
        if client is not None:
            _fermer_session(client)

    noms = ", ".join(chemin.name for chemin in ecrits)
    if not mails_ignores.retirer(chemin_mails_ignores(), entree["cle"]):
        raise ErreurGmail(
            f"Le PDF a été enregistré ({noms}), mais la liste des mails n'a pas pu "
            "être mise à jour. Vérifiez l'espace disque, puis relancez la recherche."
        )
    vus = _Vus(FICHIER_VUS).charger()
    vus.ajouter(entree["message_id"])
    vus.enregistrer()
    return ecrits
