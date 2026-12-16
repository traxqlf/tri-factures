"""Recuperation des pieces jointes PDF depuis une boite Outlook / Microsoft 365.

Contrainte de Microsoft : l'authentification simple (mot de passe, mot de passe
d'application) est desactivee pour les boites Microsoft — la seule voie est
OAuth2. Ce module utilise donc le flux **« code d'appareil »** :

1. le programme demande un code a Microsoft et l'affiche a l'utilisateur ;
2. l'utilisateur ouvre la page indiquee dans son navigateur et tape ce code ;
3. le programme attend (en interrogeant Microsoft) que l'autorisation soit
   donnee, puis memorise un jeton de rafraichissement dans
   `data/outlook_token.json`.

Ensuite, la lecture passe par Microsoft Graph en **lecture seule**
(`Mail.Read`) : les messages ne sont jamais marques comme lus, deplaces ni
modifies — c'est une regle du projet, comme pour Gmail.

Comme pour Gmail, seuls les mails dont l'objet ou le debut du texte evoque une
facture (voir `MOTS_CLES_FACTURE`) sont recuperes automatiquement. Un mail
sans mot-cle facture qui contient pourtant un PDF est mis dans la liste des
mails avec PDF non retenus (`data/outlook_mails_ignores.json`) : l'utilisateur
peut ensuite recuperer le PDF a la main, toujours en lecture seule. Les mails
deja examines sont memorises dans `data/outlook_vus.json` : ils ne sont plus
retelecharges au tri suivant, et la boite n'est jamais modifiee (aucun mail
marque comme lu). Le droit accorde est strictement `Mail.Read` : Microsoft
refuserait toute ecriture. Aucun filtre, libelle, dossier, abonnement, reglage
ou preference n'est cree ni modifie, aucun mail n'est supprime ni envoye.

Bibliotheque standard uniquement (`urllib`), aucune dependance supplementaire.

Il faut un « identifiant d'application » (client ID) cree dans Azure par le
proprietaire du logiciel : voir `docs/outlook.md`.
"""

from __future__ import annotations

import json
import logging
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from collections.abc import Iterator
from pathlib import Path
from typing import Any

from src import mails_ignores
from src.config import (
    CONFIG_DIR,
    DATA_DIR,
    ENTREE_DIR,
    OUTLOOK_JETON,
    charger_env,
    date_plancher,
    get_outlook_client_id,
    get_outlook_tenant,
)

#: Meme liste de mots-cles et meme memoire des mails deja traites que Gmail,
#: pour un comportement identique.
from src.gmail_fetcher import MOTS_CLES_FACTURE, _Vus

logger = logging.getLogger(__name__)

#: Autorite Microsoft (multi-locataire : comptes personnels et professionnels).
AUTORITE = "https://login.microsoftonline.com"

#: Base de l'API Microsoft Graph.
GRAPHE = "https://graph.microsoft.com/v1.0"

#: Droit demande : lire le courrier, et rester connecte sans ressaisie.
PORTEE = "https://graph.microsoft.com/Mail.Read offline_access openid profile"

#: Duree maximale d'attente de l'autorisation (l'utilisateur doit valider).
ATTENTE_MAX_SECONDES = 900.0

#: Taille maximale d'une piece jointe traitee (20 Mo), comme pour Gmail.
TAILLE_MAX_OCTETS = 20 * 1024 * 1024

#: Delai reseau par requete (secondes).
DELAI_RESEAU = 30.0

#: Nouvelles tentatives sur incident passager et pauses entre deux essais.
TENTATIVES_RESEAU = 3
DELAIS_RETENTATIVE = (0.5, 1.0)

#: Codes HTTP qui meritent une nouvelle tentative (surcharge/quota Microsoft).
CODES_HTTP_PASSAGERS = frozenset({429, 500, 502, 503, 504})

#: Dossiers choisis par l'utilisateur dans « Mes boites ».
FICHIER_DOSSIERS = CONFIG_DIR / "outlook_dossiers.json"

#: Dossiers qui ne contiennent jamais de facture recue : caches de la liste.
DOSSIERS_INUTILES = {"drafts", "sentitems", "deleteditems", "outbox"}

#: Profondeur maximale d'exploration des sous-dossiers.
PROFONDEUR_MAX = 4

#: Nombre maximal de dossiers proposes (un courrier professionnel en a peu).
DOSSIERS_MAX = 200

#: Mails Outlook deja examines : ils ne sont pas retelecharges au tri suivant.
FICHIER_VUS = DATA_DIR / "outlook_vus.json"

#: Marqueur dans `FICHIER_VUS` : les anciens mails ignores par mots-cles ont
#: deja ete repris dans la liste des mails avec PDF non retenus.
MARQUEUR_IGNORES = "~mails_ignores_verifies~"


def chemin_mails_ignores() -> Path:
    """Fichier des mails avec PDF non retenus, range a cote de `FICHIER_VUS`."""
    return Path(FICHIER_VUS).parent / "outlook_mails_ignores.json"


def lister_mails_ignores() -> list[dict[str, Any]]:
    """Mails avec un PDF non retenu par la recherche automatique."""
    return mails_ignores.lister_public(chemin_mails_ignores())


def trouver_mail_ignore(cle: str) -> dict[str, Any] | None:
    """Entree complete (identifiant interne compris) d'un mail non retenu."""
    return mails_ignores.trouver(chemin_mails_ignores(), str(cle or "").strip())

#: Nombre maximal de pages de mails parcourues pour trouver `limite` mails neufs.
PAGES_MAX = 20


class OutlookNonConfigure(Exception):
    """Aucun identifiant d'application : la connexion est impossible."""


# ---------------------------------------------------------------------------
# Outils HTTP
# ---------------------------------------------------------------------------
def _requete_json(
    url: str,
    *,
    methode: str = "GET",
    donnees: dict[str, str] | None = None,
    jeton: str = "",
    delai: float = DELAI_RESEAU,
) -> dict[str, Any]:
    """Appelle une API JSON et retourne le dictionnaire de reponse."""
    corps = urllib.parse.urlencode(donnees).encode("ascii") if donnees else None
    entete = {"Accept": "application/json"}
    if corps is not None:
        entete["Content-Type"] = "application/x-www-form-urlencoded"
    if jeton:
        entete["Authorization"] = f"Bearer {jeton}"

    requete = urllib.request.Request(url, data=corps, headers=entete, method=methode)
    brut = b""
    for tentative in range(1, TENTATIVES_RESEAU + 1):
        try:
            with urllib.request.urlopen(requete, timeout=delai) as reponse:
                brut = reponse.read()
            break
        except urllib.error.HTTPError as exc:
            if exc.code in CODES_HTTP_PASSAGERS and tentative < TENTATIVES_RESEAU:
                logger.warning(
                    "Microsoft surcharge (HTTP %s, tentative %d/%d) : nouvel essai dans %.1f s.",
                    exc.code,
                    tentative,
                    TENTATIVES_RESEAU,
                    DELAIS_RETENTATIVE[tentative - 1],
                )
                time.sleep(DELAIS_RETENTATIVE[tentative - 1])
                continue
            raise _erreur_lisible(exc) from exc
        except (urllib.error.URLError, OSError) as exc:
            if tentative < TENTATIVES_RESEAU:
                logger.warning(
                    "Connexion Microsoft indisponible (tentative %d/%d) : nouvel essai dans %.1f s (%s).",
                    tentative,
                    TENTATIVES_RESEAU,
                    DELAIS_RETENTATIVE[tentative - 1],
                    exc,
                )
                time.sleep(DELAIS_RETENTATIVE[tentative - 1])
                continue
            raise RuntimeError(
                f"Pas de connexion à Microsoft après {TENTATIVES_RESEAU} tentatives ({exc})"
            ) from exc

    if not brut:
        return {}
    try:
        charge = json.loads(brut.decode("utf-8", errors="replace"))
    except json.JSONDecodeError as exc:
        raise RuntimeError("Réponse de Microsoft illisible.") from exc
    return charge if isinstance(charge, dict) else {"valeur": charge}


def _erreur_lisible(exc: urllib.error.HTTPError) -> RuntimeError:
    """Transforme une erreur HTTP de Microsoft en message compréhensible."""
    code_erreur = ""
    detail = ""
    try:
        charge = json.loads(exc.read().decode("utf-8", errors="replace"))
        code_erreur = str(charge.get("error") or "")
        detail = str(charge.get("error_description") or code_erreur)
    except Exception:  # pragma: no cover - corps inattendu
        detail = ""
    detail = detail.split("\r\n")[0].strip()[:200]
    complet = f"{code_erreur} {detail}".lower()
    if "device_code" in complet:
        return RuntimeError("La demande de code n'a pas abouti, réessayez.")
    if exc.code in (400, 401) and ("invalid_client" in complet or "unauthorized_client" in complet):
        return RuntimeError(
            "L'identifiant d'application n'est pas reconnu par Microsoft. "
            "Vérifiez-le auprès de la personne qui a installé le logiciel."
        )
    if exc.code == 401:
        return RuntimeError("La connexion à Outlook a expiré : reconnectez votre boîte.")
    if exc.code == 403:
        return RuntimeError("Microsoft a refusé l'accès au courrier (droit « Mail.Read » manquant).")
    if exc.code == 429:
        return RuntimeError("Microsoft limite temporairement les demandes, réessayez dans une minute.")
    return RuntimeError(f"Microsoft a répondu {exc.code} {detail}".strip())


def _telecharger(url: str, jeton: str) -> bytes:
    """Telecharge le contenu binaire d'une piece jointe Graph."""
    requete = urllib.request.Request(
        url,
        headers={"Authorization": f"Bearer {jeton}"},
        method="GET",
    )
    for tentative in range(1, TENTATIVES_RESEAU + 1):
        try:
            with urllib.request.urlopen(requete, timeout=DELAI_RESEAU) as reponse:
                return reponse.read(TAILLE_MAX_OCTETS + 1)
        except urllib.error.HTTPError as exc:
            if exc.code in CODES_HTTP_PASSAGERS and tentative < TENTATIVES_RESEAU:
                logger.warning(
                    "Téléchargement Outlook surchargé (HTTP %s, tentative %d/%d).",
                    exc.code,
                    tentative,
                    TENTATIVES_RESEAU,
                )
                time.sleep(DELAIS_RETENTATIVE[tentative - 1])
                continue
            raise _erreur_lisible(exc) from exc
        except (urllib.error.URLError, OSError) as exc:
            if tentative < TENTATIVES_RESEAU:
                logger.warning(
                    "Téléchargement Outlook interrompu (tentative %d/%d) : %s.",
                    tentative,
                    TENTATIVES_RESEAU,
                    exc,
                )
                time.sleep(DELAIS_RETENTATIVE[tentative - 1])
                continue
            raise RuntimeError(
                f"Téléchargement impossible après {TENTATIVES_RESEAU} tentatives ({exc})"
            ) from exc
    raise RuntimeError("Téléchargement impossible.")  # pragma: no cover


# ---------------------------------------------------------------------------
# Configuration et jeton memorise
# ---------------------------------------------------------------------------
def est_configure() -> bool:
    charger_env()
    return bool(get_outlook_client_id())


def chemin_jeton() -> Path:
    return Path(OUTLOOK_JETON)


def lire_adresse() -> str:
    """Adresse de la boite connectee (vide si aucune connexion)."""
    jeton = charger_jeton()
    return str(jeton.get("adresse") or "")


def charger_jeton() -> dict[str, Any]:
    try:
        with chemin_jeton().open("r", encoding="utf-8") as flux:
            charge = json.load(flux)
        return charge if isinstance(charge, dict) else {}
    except FileNotFoundError:
        return {}
    except (json.JSONDecodeError, OSError) as exc:
        logger.warning("Jeton Outlook illisible (%s).", exc)
        return {}


def _ecrire_jeton(contenu: dict[str, Any]) -> None:
    cible = chemin_jeton()
    cible.parent.mkdir(parents=True, exist_ok=True)
    temporaire = cible.with_name("~" + cible.name)
    with temporaire.open("w", encoding="utf-8") as flux:
        json.dump(contenu, flux, ensure_ascii=False, indent=2)
    try:
        os.chmod(temporaire, 0o600)
    except OSError:  # pragma: no cover - systemes sans droits POSIX
        pass
    os.replace(temporaire, cible)


def oublier_jeton() -> None:
    """Deconnecte la boite : le jeton memorise est supprime."""
    try:
        chemin_jeton().unlink()
        logger.info("Connexion Outlook oubliee.")
    except FileNotFoundError:
        pass


def est_connecte() -> bool:
    jeton = charger_jeton()
    return bool(jeton.get("refresh_token") or jeton.get("access_token"))


# ---------------------------------------------------------------------------
# Dossiers surveilles
# ---------------------------------------------------------------------------
def dossiers_surveilles() -> list[dict[str, str]]:
    """Dossiers choisis dans l'interface (vide = la boite de reception seule)."""
    try:
        with FICHIER_DOSSIERS.open("r", encoding="utf-8") as flux:
            donnees = json.load(flux)
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return []
    if not isinstance(donnees, list):
        return []
    dossiers: list[dict[str, str]] = []
    for entree in donnees:
        if not isinstance(entree, dict):
            continue
        identifiant = str(entree.get("id") or "").strip()
        if not identifiant:
            continue
        dossiers.append({"id": identifiant, "nom": str(entree.get("nom") or "Dossier")})
    return dossiers


def definir_dossiers_surveilles(dossiers: list[dict[str, Any]]) -> None:
    """Memorise les dossiers a surveiller (une liste vide rend le choix par defaut)."""
    propres: list[dict[str, str]] = []
    vus: set[str] = set()
    for entree in dossiers or []:
        if not isinstance(entree, dict):
            continue
        identifiant = str(entree.get("id") or "").strip()
        if not identifiant or identifiant in vus:
            continue
        vus.add(identifiant)
        propres.append({"id": identifiant, "nom": str(entree.get("nom") or "Dossier")})

    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    provisoire = FICHIER_DOSSIERS.with_suffix(".json.tmp")
    try:
        provisoire.write_text(
            json.dumps(propres, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        os.replace(provisoire, FICHIER_DOSSIERS)
    except OSError:
        logger.exception("Dossiers Outlook impossibles a memoriser")
        return
    logger.info(
        "Dossiers Outlook surveilles : %s",
        ", ".join(dossier["nom"] for dossier in propres) or "boite de reception",
    )


# ---------------------------------------------------------------------------
# Flux « code d'appareil »
# ---------------------------------------------------------------------------
def _bout_autorite(chemin: str) -> str:
    charger_env()
    locataire = get_outlook_tenant() or "common"
    return f"{AUTORITE}/{locataire}/oauth2/v2.0/{chemin}"


def demander_code(client_id: str | None = None) -> dict[str, Any]:
    """Demande un code a Microsoft et retourne les consignes pour l'utilisateur."""
    charger_env()
    identifiant = (client_id or get_outlook_client_id()).strip()
    if not identifiant:
        raise OutlookNonConfigure(
            "Aucun identifiant d'application Outlook n'est enregistré."
        )

    reponse = _requete_json(
        _bout_autorite("devicecode"),
        methode="POST",
        donnees={"client_id": identifiant, "scope": PORTEE},
    )
    if not reponse.get("device_code"):
        raise RuntimeError("Microsoft n'a pas renvoyé de code de connexion.")
    return {
        "device_code": str(reponse["device_code"]),
        "user_code": str(reponse.get("user_code") or ""),
        "verification_uri": str(
            reponse.get("verification_uri") or "https://microsoft.com/devicelogin"
        ),
        "message": str(reponse.get("message") or ""),
        "expires_in": float(reponse.get("expires_in") or ATTENTE_MAX_SECONDES),
        "interval": float(reponse.get("interval") or 5.0),
    }


def attendre_autorisation(
    code: dict[str, Any], client_id: str | None = None
) -> dict[str, Any]:
    """Interroge Microsoft jusqu'a l'autorisation de l'utilisateur (ou l'expiration).

    Le jeton de rafraichissement est memorise des que l'accord est donne.
    """
    charger_env()
    identifiant = (client_id or get_outlook_client_id()).strip()
    bout = _bout_autorite("token")
    echeance = time.monotonic() + min(
        float(code.get("expires_in") or ATTENTE_MAX_SECONDES), ATTENTE_MAX_SECONDES
    )
    intervalle = max(2.0, float(code.get("interval") or 5.0))

    while time.monotonic() < echeance:
        time.sleep(intervalle)
        try:
            reponse = _requete_json(
                bout,
                methode="POST",
                donnees={
                    "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                    "client_id": identifiant,
                    "device_code": str(code.get("device_code") or ""),
                },
            )
        except RuntimeError as exc:
            message = str(exc).lower()
            if "authorization_pending" in message:
                continue
            if "slow_down" in message:
                intervalle = min(intervalle + 5.0, 30.0)
                continue
            if "expired_token" in message:
                raise RuntimeError("Le code a expiré, recommencez la connexion.") from exc
            if "declined" in message:
                raise RuntimeError("L'autorisation a été refusée dans le navigateur.") from exc
            raise

        if reponse.get("access_token") or reponse.get("refresh_token"):
            return _memoriser(reponse, identifiant)

    raise RuntimeError("Le code a expiré avant l'autorisation. Recommencez la connexion.")


def _memoriser(reponse: dict[str, Any], client_id: str) -> dict[str, Any]:
    jeton = {
        "client_id": client_id,
        "access_token": str(reponse.get("access_token") or ""),
        "refresh_token": str(reponse.get("refresh_token") or ""),
        "expires_at": time.time() + float(reponse.get("expires_in") or 3600),
        "adresse": "",
    }
    adresse = _adresse_boite(str(jeton["access_token"])) if jeton["access_token"] else ""
    if adresse:
        jeton["adresse"] = adresse
    _ecrire_jeton(jeton)
    logger.info("Boite Outlook connectee : %s", adresse or "adresse inconnue")
    return jeton


def _adresse_boite(jeton: str) -> str:
    try:
        profil = _requete_json(
            f"{GRAPHE}/me?$select=displayName,mail,userPrincipalName", jeton=jeton
        )
    except RuntimeError as exc:
        logger.debug("Profil Outlook illisible : %s", exc)
        return ""
    return str(
        profil.get("mail") or profil.get("userPrincipalName") or profil.get("displayName") or ""
    )


def jeton_valide() -> str:
    """Retourne un jeton d'acces utilisable, en le renouvelant si besoin."""
    jeton = charger_jeton()
    if not jeton:
        raise RuntimeError("Aucune boîte Outlook connectée.")
    if jeton.get("access_token") and float(jeton.get("expires_at") or 0) > time.time() + 60:
        return str(jeton["access_token"])

    rafraichissement = str(jeton.get("refresh_token") or "")
    identifiant = str(jeton.get("client_id") or get_outlook_client_id())
    if not rafraichissement or not identifiant:
        raise RuntimeError("La connexion à Outlook a expiré : reconnectez votre boîte.")

    try:
        reponse = _requete_json(
            _bout_autorite("token"),
            methode="POST",
            donnees={
                "grant_type": "refresh_token",
                "client_id": identifiant,
                "refresh_token": rafraichissement,
                "scope": PORTEE,
            },
        )
    except RuntimeError as exc:
        oublier_jeton()
        raise RuntimeError(
            "La connexion à Outlook a expiré : reconnectez votre boîte."
        ) from exc

    jeton["access_token"] = str(reponse.get("access_token") or "")
    jeton["expires_at"] = time.time() + float(reponse.get("expires_in") or 3600)
    jeton["refresh_token"] = str(reponse.get("refresh_token") or rafraichissement)
    _ecrire_jeton(jeton)
    return jeton["access_token"]


# ---------------------------------------------------------------------------
# Recuperation des factures (lecture seule)
# ---------------------------------------------------------------------------
#: Windows 11 refuse un chemin complet de plus de 260 caracteres : un nom
#: de piece jointe tres long faisait echouer l'enregistrement.
LONGUEUR_NOM_FICHIER = 90


def _nom_fichier_sur(nom: str) -> str:
    nom = Path(nom).name
    nom = re.sub(r"[^\w\-. ]", "_", nom, flags=re.UNICODE)
    nom = re.sub(r"\s+", "_", nom).strip("._") or "piece_jointe.pdf"
    if len(nom) > LONGUEUR_NOM_FICHIER:
        chemin = Path(nom)
        suffixe = chemin.suffix[:10]
        nom = chemin.stem[: LONGUEUR_NOM_FICHIER - len(suffixe)].strip("._") + suffixe
    return nom


def _chemin_libre(dossier: Path, nom: str) -> Path:
    """Evite d'ecraser un fichier deja present dans le dossier d'arrivee."""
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


def _ressemble_a_une_facture(message: dict[str, Any]) -> bool:
    """Filtre souple, identique a celui de Gmail : objet ou debut du corps
    du mail evoquant une facture."""
    texte = f"{message.get('subject') or ''} {message.get('bodyPreview') or ''}".lower()
    return any(mot in texte for mot in MOTS_CLES_FACTURE)


def _expediteur_message(message: dict[str, Any]) -> str:
    """Expediteur lisible d'un message Graph (nom et adresse)."""
    expediteur = message.get("from")
    if not isinstance(expediteur, dict):
        return ""
    adresse = expediteur.get("emailAddress")
    if not isinstance(adresse, dict):
        return ""
    nom = str(adresse.get("name") or "").strip()
    courriel = str(adresse.get("address") or "").strip()
    if nom and courriel and nom.lower() != courriel.lower():
        return f"{nom} <{courriel}>"
    return nom or courriel


def _date_message(message: dict[str, Any]) -> str:
    """Date de reception au format AAAA-MM-JJ (vide si absente)."""
    brut = str(message.get("receivedDateTime") or "")
    return brut[:10] if re.match(r"^\d{4}-\d{2}-\d{2}", brut) else ""


def _piece_pdf(piece: dict[str, Any]) -> tuple[str, bool]:
    """Nom nettoye de la piece jointe et vrai si c'est un PDF."""
    nom = _nom_fichier_sur(str(piece.get("name") or "piece_jointe.pdf"))
    type_contenu = str(piece.get("contentType") or "").lower()
    return nom, type_contenu == "application/pdf" or nom.lower().endswith(".pdf")


def _url_piece(identifiant: str, piece: dict[str, Any]) -> str:
    """Adresse Graph pour telecharger le contenu d'une piece jointe."""
    return (
        f"{GRAPHE}/me/messages/{urllib.parse.quote(identifiant)}"
        f"/attachments/{urllib.parse.quote(str(piece.get('id') or ''))}/$value"
    )


def _noms_pdf(pieces: list[dict[str, Any]]) -> list[str]:
    """Noms des PDF utilisables d'un mail (hors fichiers trop volumineux)."""
    noms: list[str] = []
    for piece in pieces:
        nom, est_pdf = _piece_pdf(piece)
        if not est_pdf:
            continue
        if float(piece.get("size") or 0) > TAILLE_MAX_OCTETS:
            continue
        noms.append(nom)
    return noms


def _telecharger_piece(
    jeton: str, identifiant: str, piece: dict[str, Any], nom: str, est_pdf: bool
) -> bytes | None:
    """Telecharge une piece jointe et controle sa taille et son type.

    Retourne None si la piece doit etre ignoree ; une panne reseau leve
    RuntimeError, comme `_telecharger`.
    """
    if float(piece.get("size") or 0) > TAILLE_MAX_OCTETS:
        logger.warning("Pièce jointe ignorée (trop volumineuse) : %s", nom)
        return None
    contenu = _telecharger(_url_piece(identifiant, piece), jeton)
    if est_pdf and not contenu.startswith(b"%PDF"):
        logger.warning("Fichier ignoré (pas un PDF valide) : %s", nom)
        return None
    if len(contenu) > TAILLE_MAX_OCTETS:
        logger.warning("Pièce jointe ignorée (trop volumineuse) : %s", nom)
        return None
    return contenu


def _pdf_sans_mot_cle(jeton: str, identifiant: str) -> list[str] | None:
    """Noms des PDF d'un mail sans mot-cle facture ; None si lecture impossible."""
    try:
        pieces = _pieces_jointes(jeton, identifiant)
    except RuntimeError as exc:
        logger.warning(
            "Pièces jointes illisibles pour un mail sans mot-clé facture : %s", exc
        )
        return None
    return _noms_pdf(pieces)


def _enregistrer_mail_ignore(
    message: dict[str, Any], identifiant: str, noms_pdf: list[str]
) -> bool:
    """Ajoute un mail rejete par les mots-cles ; vrai si l'ecriture a reussi."""
    sujet = " ".join(str(message.get("subject") or "").split())
    entree = {
        "cle": mails_ignores.cle_mail("outlook", identifiant),
        "fournisseur": "outlook",
        "message_id": identifiant,
        "boite": "Outlook",
        "objet": sujet,
        "expediteur": _expediteur_message(message),
        "date": _date_message(message),
        "pieces": noms_pdf,
        "raison": "Objet ou texte sans mot-clé facture",
    }
    if mails_ignores.ajouter(chemin_mails_ignores(), entree) is None:
        return False
    logger.info(
        "Mail avec PDF non retenu (Outlook) : %s", sujet or "(sans objet)"
    )
    return True


def _migrer_anciens_mails_ignores(
    jeton: str,
    dossiers: list[dict[str, str]],
    deja_vus: _Vus,
    depuis: str = "",
) -> bool:
    """Reprend les mails ignores avant l'arrivee de la liste manuelle.

    Les mails deja examines restent non lus dans Outlook : on les retrouve
    donc avec la meme recherche Graph. Seuls ceux qui n'avaient pas ete
    retenus par les mots-cles et qui portent un PDF sont ajoutes a la liste.
    Retourne faux si la liste n'a pas pu etre enregistree.
    """
    ajoutes = 0
    for dossier in dossiers:
        for message in _parcourir_messages(jeton, dossier["id"], depuis, 200):
            identifiant = str(message.get("id") or "")
            if not identifiant or identifiant not in deja_vus:
                continue
            if _ressemble_a_une_facture(message):
                continue
            noms_pdf = _pdf_sans_mot_cle(jeton, identifiant)
            if not noms_pdf:
                continue
            if not _enregistrer_mail_ignore(message, identifiant, noms_pdf):
                return False
            ajoutes += 1
    if ajoutes:
        logger.info(
            "%d ancien(s) mail(s) Outlook avec PDF non retenu ajouté(s) à la liste.",
            ajoutes,
        )
    return True


def _parcourir_messages(
    jeton: str, dossier_id: str, depuis: str, taille_page: int
) -> Iterator[dict[str, Any]]:
    """Parcourt les mails non lus avec pieces jointes d'un dossier (lecture seule)."""
    filtre = "isRead eq false and hasAttachments eq true"
    plancher = date_plancher(depuis)
    if plancher:
        filtre += f" and receivedDateTime ge {plancher}T00:00:00Z"
    parametres = urllib.parse.urlencode(
        {
            "$filter": filtre,
            "$select": "id,subject,receivedDateTime,bodyPreview,from",
            "$top": str(taille_page),
        }
    )
    adresse = (
        f"{GRAPHE}/me/mailFolders/{urllib.parse.quote(dossier_id)}/messages?{parametres}"
    )
    pages = 0
    while adresse and pages < PAGES_MAX:
        pages += 1
        reponse = _requete_json(adresse, jeton=jeton)
        for message in reponse.get("value") or []:
            if isinstance(message, dict):
                yield message
        suivant = reponse.get("@odata.nextLink")
        adresse = str(suivant) if suivant else ""


def _messages_a_examiner(
    jeton: str,
    limite: int,
    dossier_id: str,
    depuis: str = "",
    deja_vus: set[str] | None = None,
) -> list[dict[str, Any]]:
    """Liste les mails non lus ayant des pieces jointes (aucune modification).

    Les mails deja examines (`deja_vus`) sont ecartes : ils ne consomment donc
    pas la limite, sinon les plus anciens mails neufs ne seraient jamais lus.
    Graph renvoie au plus 200 mails par page : on suit les pages suivantes
    jusqu'a obtenir `limite` mails neufs (ou epuisement de la boite).
    """
    if limite <= 0:
        return []
    retenus: list[dict[str, Any]] = []
    for message in _parcourir_messages(
        jeton, dossier_id, depuis, max(1, min(limite, 200))
    ):
        if deja_vus and str(message.get("id") or "") in deja_vus:
            continue
        retenus.append(dict(message))
        if len(retenus) >= limite:
            break
    return retenus


def _dossier_reception(jeton: str) -> dict[str, str]:
    """Identifiant et nom de la boite de reception (choix par defaut)."""
    reponse = _requete_json(
        f"{GRAPHE}/me/mailFolders/inbox?$select=id,displayName", jeton=jeton
    )
    return {
        "id": str(reponse.get("id") or "inbox"),
        "nom": str(reponse.get("displayName") or "Boîte de réception"),
    }


def _dossiers_a_examiner(jeton: str) -> list[dict[str, str]]:
    """Dossiers choisis par l'utilisateur ; la boite de reception par defaut."""
    choisis = dossiers_surveilles()
    if choisis:
        return choisis
    try:
        return [_dossier_reception(jeton)]
    except RuntimeError as exc:
        logger.warning("Boite de reception Outlook illisible : %s", exc)
        return [{"id": "inbox", "nom": "Boîte de réception"}]


def _lister_sous_dossiers(
    jeton: str, parent: str | None, chemin: str, profondeur: int, trouves: list[dict[str, Any]]
) -> None:
    """Ajoute les dossiers d'un niveau, puis descend dans les sous-dossiers."""
    if profondeur > PROFONDEUR_MAX or len(trouves) >= DOSSIERS_MAX:
        return
    adresse = (
        f"{GRAPHE}/me/mailFolders"
        if parent is None
        else f"{GRAPHE}/me/mailFolders/{urllib.parse.quote(parent)}/childFolders"
    )
    parametres = urllib.parse.urlencode(
        {"$top": "100", "$select": "id,displayName,childFolderCount,totalItemCount,wellKnownName"}
    )
    reponse = _requete_json(f"{adresse}?{parametres}", jeton=jeton)
    dossiers = [dict(entree) for entree in reponse.get("value") or [] if isinstance(entree, dict)]

    for dossier in dossiers:
        if len(trouves) >= DOSSIERS_MAX:
            return
        identifiant = str(dossier.get("id") or "")
        if not identifiant:
            continue
        nom = str(dossier.get("displayName") or "Dossier")
        nom_complet = f"{chemin} / {nom}" if chemin else nom
        connu = str(dossier.get("wellKnownName") or "")
        if connu in DOSSIERS_INUTILES:
            continue
        trouves.append(
            {
                "id": identifiant,
                "nom": nom_complet,
                "nombre": int(dossier.get("totalItemCount") or 0),
                "defaut": connu == "inbox" or identifiant == "inbox",
            }
        )
        if int(dossier.get("childFolderCount") or 0) > 0:
            _lister_sous_dossiers(jeton, identifiant, nom_complet, profondeur + 1, trouves)


def dossiers_disponibles() -> list[dict[str, Any]]:
    """Tous les dossiers du courrier, pour les proposer dans l'interface."""
    jeton = jeton_valide()
    trouves: list[dict[str, Any]] = []
    _lister_sous_dossiers(jeton, None, "", 0, trouves)
    return trouves


def _pieces_jointes(jeton: str, message_id: str) -> list[dict[str, Any]]:
    parametres = urllib.parse.urlencode({"$select": "id,name,contentType,size"})
    reponse = _requete_json(
        f"{GRAPHE}/me/messages/{urllib.parse.quote(message_id)}/attachments?{parametres}",
        jeton=jeton,
    )
    pieces = reponse.get("value")
    return [dict(piece) for piece in pieces or [] if isinstance(piece, dict)]


def recuperer_factures(
    dossier_destination: Path | None = None, limite: int = 50, depuis: str = ""
) -> list[Path]:
    """Telecharge les PDF (et archives ZIP) des mails non lus de la boite Outlook.

    `depuis` limite la recherche aux mails recus a partir de ce mois
    ("2023-09" pour septembre 2023) ; vide = toute la boite.

    Les messages ne sont ni marques comme lus, ni deplaces : la boite reste
    exactement dans l'etat ou l'utilisateur l'a laissee.

    Returns:
        La liste des fichiers reellement ecrits dans `entree_factures/`.
    """
    destination = Path(dossier_destination or ENTREE_DIR)
    destination.mkdir(parents=True, exist_ok=True)

    if not est_configure():
        raise OutlookNonConfigure("Aucun identifiant d'application Outlook n'est enregistré.")
    if not est_connecte():
        raise RuntimeError("Aucune boîte Outlook connectée.")

    jeton = jeton_valide()
    ecrits: list[Path] = []
    messages: list[dict[str, Any]] = []
    vus: set[str] = set()
    deja_vus = _Vus(FICHIER_VUS).charger()
    erreurs: list[str] = []
    dossiers = _dossiers_a_examiner(jeton)
    if MARQUEUR_IGNORES not in deja_vus:
        if not deja_vus.identifiants:
            deja_vus.ajouter(MARQUEUR_IGNORES)
        else:
            try:
                if _migrer_anciens_mails_ignores(jeton, dossiers, deja_vus, depuis):
                    deja_vus.ajouter(MARQUEUR_IGNORES)
            except RuntimeError as exc:
                logger.warning(
                    "Reprise des anciens mails ignorés Outlook impossible : %s", exc
                )
    for dossier in dossiers:
        if len(messages) >= limite:
            break
        try:
            trouves = _messages_a_examiner(
                jeton,
                limite - len(messages),
                dossier["id"],
                depuis,
                deja_vus.identifiants,
            )
        except RuntimeError as exc:
            logger.warning("Dossier Outlook « %s » illisible : %s", dossier["nom"], exc)
            erreurs.append(str(exc))
            continue
        for message in trouves:
            identifiant = str(message.get("id") or "")
            if not identifiant or identifiant in vus:
                continue
            vus.add(identifiant)
            message["dossier"] = dossier["nom"]
            messages.append(message)
    if not messages and erreurs and len(erreurs) == len(dossiers):
        raise RuntimeError(erreurs[0])
    logger.info(
        "%d mail(s) non lu(s) avec pièce jointe à examiner dans : %s.",
        len(messages),
        ", ".join(dossier["nom"] for dossier in dossiers),
    )

    for message in messages:
        identifiant = str(message.get("id") or "")
        if not identifiant or identifiant in deja_vus:
            continue
        if not _ressemble_a_une_facture(message):
            noms_pdf = _pdf_sans_mot_cle(jeton, identifiant)
            if noms_pdf is None:
                # Incident passager : le mail sera reexamine au prochain tri.
                continue
            if noms_pdf:
                if not _enregistrer_mail_ignore(message, identifiant, noms_pdf):
                    logger.warning(
                        "Liste des mails avec PDF non retenus non enregistrée : "
                        "le mail sera réexaminé à la prochaine recherche."
                    )
                    continue
            else:
                logger.debug(
                    "Mail ignore (objet sans mot-cle facture, dossier %s) : %s",
                    message.get("dossier"),
                    message.get("subject"),
                )
            deja_vus.ajouter(identifiant)
            continue
        try:
            pieces = _pieces_jointes(jeton, identifiant)
        except RuntimeError as exc:
            logger.warning("Pièces jointes illisibles pour un mail : %s", exc)
            continue
        echec = False
        for piece in pieces:
            nom, est_pdf = _piece_pdf(piece)
            est_zip = nom.lower().endswith(".zip")
            if not est_pdf and not est_zip:
                continue
            try:
                contenu = _telecharger_piece(jeton, identifiant, piece, nom, est_pdf)
            except RuntimeError as exc:
                logger.warning("Téléchargement impossible pour %s : %s", nom, exc)
                echec = True
                continue
            if contenu is None:
                continue
            chemin = _chemin_libre(destination, nom)
            chemin.write_bytes(contenu)
            ecrits.append(chemin)
            logger.info("Fichier récupéré depuis Outlook : %s", chemin.name)
        # Un telechargement en echec sera retente au prochain tri.
        if not echec:
            deja_vus.ajouter(identifiant)

    deja_vus.enregistrer()
    logger.info("%d fichier(s) récupéré(s) depuis Outlook.", len(ecrits))
    return ecrits


def recuperer_mail_ignore(
    cle: str, dossier_destination: Path | None = None
) -> list[Path]:
    """Recupere a la demande les PDF d'un mail de la liste, en lecture seule.

    Seules des requetes GET sont envoyees a Microsoft Graph : le mail n'est
    ni marque comme lu, ni deplace, ni modifie. L'entree est retiree de la
    liste seulement quand tous ses PDF sont enregistres.
    """
    entree = trouver_mail_ignore(cle)
    if entree is None:
        raise RuntimeError("Ce mail n'est plus dans la liste.")
    if not est_configure():
        raise OutlookNonConfigure("Aucun identifiant d'application Outlook n'est enregistré.")
    if not est_connecte():
        raise RuntimeError("Aucune boîte Outlook connectée.")
    jeton = jeton_valide()
    identifiant = str(entree.get("message_id") or "")
    try:
        pieces = _pieces_jointes(jeton, identifiant)
    except RuntimeError as exc:
        raise RuntimeError(
            f"Le PDF n'a pas pu être récupéré depuis Outlook ({exc})."
        ) from exc

    a_telecharger: list[tuple[str, bytes]] = []
    for piece in pieces:
        nom, est_pdf = _piece_pdf(piece)
        if not est_pdf:
            continue
        try:
            contenu = _telecharger_piece(jeton, identifiant, piece, nom, True)
        except RuntimeError as exc:
            raise RuntimeError(
                f"Le PDF n'a pas pu être récupéré depuis Outlook ({exc})."
            ) from exc
        if contenu is None:
            continue
        a_telecharger.append((nom, contenu))
    if not a_telecharger:
        raise RuntimeError("Ce mail ne contient plus de PDF lisible.")

    destination = Path(dossier_destination or ENTREE_DIR)
    try:
        destination.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise RuntimeError("Le dossier d'arrivée n'est pas accessible.") from exc
    ecrits: list[Path] = []
    for nom, contenu in a_telecharger:
        chemin = _chemin_libre(destination, nom)
        try:
            chemin.write_bytes(contenu)
        except OSError as exc:
            raise RuntimeError(
                "Le PDF n'a pas pu être enregistré dans le dossier d'arrivée."
            ) from exc
        ecrits.append(chemin)
        logger.info("PDF récupéré à la main depuis Outlook : %s", chemin.name)

    noms = ", ".join(chemin.name for chemin in ecrits)
    if not mails_ignores.retirer(chemin_mails_ignores(), entree["cle"]):
        raise RuntimeError(
            f"Le PDF a été enregistré ({noms}), mais la liste des mails n'a pas pu "
            "être mise à jour. Vérifiez l'espace disque, puis relancez la recherche."
        )
    vus = _Vus(FICHIER_VUS).charger()
    vus.ajouter(identifiant)
    vus.enregistrer()
    return ecrits


# ---------------------------------------------------------------------------
# Resume pour l'interface
# ---------------------------------------------------------------------------
def etat_interface() -> dict[str, Any]:
    """Etat de la connexion, sans detail technique."""
    jeton = charger_jeton()
    return {
        "outlook_disponible": est_configure(),
        "outlook_connecte": bool(jeton.get("refresh_token") or jeton.get("access_token")),
        "outlook_adresse": str(jeton.get("adresse") or ""),
        "outlook_dossiers": dossiers_surveilles(),
    }
