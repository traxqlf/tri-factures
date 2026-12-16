"""Chemins, dossiers et configuration partages par tout le pipeline.

Tous les dossiers de travail sont derives de la racine du projet afin que le
pipeline soit independant du repertoire courant d'ou il est lance.
"""

from __future__ import annotations

import json
import os
from dataclasses import dataclass
from pathlib import Path

from dotenv import load_dotenv

# ---------------------------------------------------------------------------
# Racine du projet (le dossier qui contient main.py / ce package)
# ---------------------------------------------------------------------------
RACINE = Path(__file__).resolve().parent.parent

CONFIG_DIR = RACINE / "config"
DATA_DIR = RACINE / "data"
LOG_DIR = RACINE / "logs"

ENTREE_DIR = RACINE / "entree_factures"
ARCHIVES_DIR = RACINE / "archives_fournisseurs"
A_VERIFIER_DIR = RACINE / "A_VERIFIER"
DOUBLONS_DIR = RACINE / "doublons_ignores"
#: Devis, bons de livraison et autres documents qui ne sont pas des factures.
ECARTES_DIR = RACINE / "documents_ecartes"
ARCHIVES_ZIP_DIR = ARCHIVES_DIR / "_archives_zip"

DB_PATH = DATA_DIR / "factures.db"
SUIVI_XLSX = DATA_DIR / "suivi_factures.xlsx"
TVA_XLSX = DATA_DIR / "calcul_tva.xlsx"

#: Dossier remis au comptable (ecritures, tableaux et copies des PDF).
COMPTABLE_DIR = RACINE / "pour_mon_comptable"

#: Copies de securite hebdomadaires (base, tableaux, ecritures comptables).
SAUVEGARDES_DIR = RACINE / "sauvegardes"

#: Jeton de connexion Outlook (contient un jeton de rafraichissement : secret).
OUTLOOK_JETON = DATA_DIR / "outlook_token.json"

FICHIER_FOURNISSEURS = CONFIG_DIR / "fournisseurs.json"

#: Tolerance (en euros) admise sur le controle mathematique HT + TVA = TTC.
TOLERANCE_MATH = 0.02

#: Tolerance (en euros) pour la coherence du detail de TVA. Plus stricte que
#: TOLERANCE_MATH : un centime de TVA perdu doit etre signale.
TOLERANCE_TVA = 0.001

#: Montant au-dela duquel une lecture est consideree comme aberrante.
MONTANT_MAXIMUM = 10_000_000.0

#: Montant TTC au-dessus duquel une facture coherente attend une validation
#: humaine avant d'etre comptabilisee. Les avoirs restent automatiques.
SEUIL_VALIDATION_HUMAINE = 2000.0

#: Taux de TVA pris en charge par le tableau de calcul.
TAUX_TVA_SUPPORTES = [20.0, 10.0, 5.5, 0.0]

#: Pause minimale entre deux appels a l'API Gemini (palier gratuit).
#: 5 s laisse passer environ 12 factures par minute, sous la limite du palier
#: gratuit : assez rapide pour l'utilisateur, sans provoquer de refus de quota.
PAUSE_API_SECONDES = 5.0

#: Modele utilise par defaut pour tous les utilisateurs ; surchargeable via
#: GEMINI_MODEL. Le modele « lite » est retenu : la lecture d'une facture vers
#: un schema strict n'a pas besoin de raisonnement, et son quota gratuit est
#: bien plus large que celui des modeles « flash » complets. La version 3.5
#: repond en quelques secondes, alors que la 3.1 mettait parfois 25 s par
#: facture et tombait souvent en « service indisponible ».
GEMINI_MODEL_DEFAUT = "gemini-3.5-flash-lite"

#: Extension des PDF.
EXT_PDF = ".pdf"

#: Page du portail Agiris ou se trouvent les factures recues (espace ANTHINEA),
#: ouverte par le bouton « Ouvrir le portail Agiris » de l'interface. Aucun
#: identifiant n'est enregistre : le navigateur de l'utilisateur se connecte.
PORTAL_AGIRIS = (
    "https://agiris.cecurity.com/demat/v2/ce4f1eb6-794e-49a2-8259-38b4de32fa43"
    "/app/einvoice-inbound/invoices/follow-up"
)


def date_plancher(valeur: str | None) -> str:
    """Traduit « 2023-09 » en premier jour du mois (AAAA-MM-JJ).

    Sert de limite de recherche dans les boites mail : aucune facture plus
    ancienne que ce jour n'est lue. Une valeur vide signifie « toutes les
    dates » ; une valeur illisible est ignoree plutot que de tout bloquer.
    """
    texte = str(valeur or "").strip()
    if not texte:
        return ""
    morceaux = texte.split("-")
    if len(morceaux) < 2:
        return ""
    try:
        annee, mois = int(morceaux[0]), int(morceaux[1])
    except ValueError:
        return ""
    if not (1990 <= annee <= 2999 and 1 <= mois <= 12):
        return ""
    return f"{annee:04d}-{mois:02d}-01"


def charger_env() -> None:
    """Charge le fichier .env sans jamais ecraser une variable deja definie.

    Les variables presentes dans l'environnement du processus (utile pour les
    tests et le cron) restent prioritaires sur le contenu du .env.
    """
    load_dotenv(RACINE / ".env", override=False)


def creer_dossiers() -> None:
    """Cree l'arborescence de travail si elle n'existe pas encore."""
    for dossier in (
        DATA_DIR,
        LOG_DIR,
        ENTREE_DIR,
        ARCHIVES_DIR,
        A_VERIFIER_DIR,
        DOUBLONS_DIR,
        ECARTES_DIR,
        ARCHIVES_ZIP_DIR,
    ):
        dossier.mkdir(parents=True, exist_ok=True)


def get_gemini_api_key() -> str:
    charger_env()
    return (os.getenv("GEMINI_API_KEY") or "").strip()


def get_gmail_identifiants() -> tuple[str, str]:
    """Retourne (adresse, mot de passe d'application), possiblement vides.

    Priorite aux reglages saisis dans l'interface (`config/app_settings.json`),
    puis au `.env` : une boite connectee depuis la fenetre du logiciel fonctionne
    donc sans jamais toucher au fichier `.env`.
    """
    charger_env()
    adresse = ""
    mot_de_passe = ""
    try:
        with (CONFIG_DIR / "app_settings.json").open("r", encoding="utf-8") as flux:
            reglages = json.load(flux)
        if isinstance(reglages, dict):
            adresse = str(reglages.get("gmail_adresse") or "").strip()
            mot_de_passe = str(reglages.get("gmail_mot_de_passe") or "").strip()
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        pass
    return (
        adresse or (os.getenv("GMAIL_ADDRESS") or "").strip(),
        mot_de_passe or (os.getenv("GMAIL_APP_PASSWORD") or "").strip(),
    )


def get_gemini_model() -> str:
    charger_env()
    return (os.getenv("GEMINI_MODEL") or "").strip() or GEMINI_MODEL_DEFAUT


def get_outlook_client_id() -> str:
    """Identifiant d'application Microsoft (Azure) autorisant la lecture Outlook.

    Priorite au `.env` (installation partagee), puis au reglage enregistre par
    l'interface dans `config/app_settings.json`. Lecture directe du fichier pour
    eviter un import circulaire avec `src.settings`.
    """
    charger_env()
    identifiant = (os.getenv("OUTLOOK_CLIENT_ID") or "").strip()
    if identifiant:
        return identifiant
    try:
        with (CONFIG_DIR / "app_settings.json").open("r", encoding="utf-8") as flux:
            reglages = json.load(flux)
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return ""
    valeur = reglages.get("outlook_client_id") if isinstance(reglages, dict) else ""
    return str(valeur or "").strip()


def get_outlook_tenant() -> str:
    """Locataire Microsoft : "common" accepte les comptes personnels et pro."""
    charger_env()
    return (os.getenv("OUTLOOK_TENANT") or "").strip() or "common"


# ---------------------------------------------------------------------------
# Emplacements de travail
# ---------------------------------------------------------------------------
@dataclass(frozen=True)
class Chemins:
    """Dossiers et fichiers utilises par le pipeline.

    Les valeurs par defaut correspondent a l'arborescence du projet ;
    l'application graphique les remplace par les choix de l'utilisateur.
    """

    entree: Path = ENTREE_DIR
    archives: Path = ARCHIVES_DIR
    suivi_xlsx: Path = SUIVI_XLSX
    tva_xlsx: Path = TVA_XLSX
    base_db: Path = DB_PATH
    a_verifier: Path = A_VERIFIER_DIR
    doublons: Path = DOUBLONS_DIR
    ecartes: Path = ECARTES_DIR
    comptable: Path = COMPTABLE_DIR
    #: Dossier choisi pour une copie hors de l'ordinateur (facultatif).
    copie_sauvegardes: Path | None = None
    #: Dossier des sauvegardes chiffrees et chemin du verrou d'exploitation.
    #: Les tests les remplacent par des dossiers temporaires.
    sauvegardes: Path = SAUVEGARDES_DIR
    verrou: Path = DATA_DIR / ".operations.lock"

    @property
    def archives_zip(self) -> Path:
        return self.archives / "_archives_zip"

    @classmethod
    def par_defaut(cls) -> "Chemins":
        return cls()

    def creer(self) -> None:
        """Cree tous les dossiers necessaires (fichiers Excel et base compris)."""
        for dossier in (
            self.entree,
            self.archives,
            self.archives_zip,
            self.a_verifier,
            self.doublons,
            self.ecartes,
        ):
            Path(dossier).mkdir(parents=True, exist_ok=True)
        for fichier in (self.suivi_xlsx, self.tva_xlsx, self.base_db):
            Path(fichier).parent.mkdir(parents=True, exist_ok=True)
