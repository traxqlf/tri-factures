"""Reglages de l'application graphique, memorises dans config/app_settings.json.

Chaque choix fait dans l'interface (dossiers, classeurs Excel, fournisseur d'IA)
est ecrit immediatement dans ce fichier, puis relu au demarrage suivant. Les cles
d'API sont rangees dans le trousseau du systeme (macOS ou Windows) ; le fichier
de reglages reste la solution de secours s'il est indisponible. Les chemins
relatifs sont interpretes depuis la racine du projet.
"""

from __future__ import annotations

import json
import logging
import os
import re
from pathlib import Path
from typing import Any

from src import trousseau
from src.config import CONFIG_DIR, RACINE, Chemins, get_gemini_api_key, get_outlook_client_id
from src.trousseau import ErreurTrousseau, Trousseau

logger = logging.getLogger(__name__)

FICHIER_REGLAGES = CONFIG_DIR / "app_settings.json"

#: Champs de cles API et nom du service correspondant dans le trousseau.
SERVICES_TROUSSEAU = {
    "cle_api": trousseau.SERVICE_GEMINI,
    "cle_api_claude": trousseau.SERVICE_CLAUDE,
}
NOMS_CLES = {"cle_api": "Gemini", "cle_api_claude": "Claude"}

#: Valeurs par defaut, telles que livrees.
DEFAUTS: dict[str, Any] = {
    "dossier_entree": "./entree_factures",
    "dossier_archives": "./archives_fournisseurs",
    "fichier_suivi_excel": "./data/suivi_factures.xlsx",
    "fichier_tva_excel": "./data/calcul_tva.xlsx",
    "dossier_comptable": "./pour_mon_comptable",
    "dossier_copie_sauvegardes": "",
    "fournisseur_ia": "gemini",
    "cle_api": "",
    "cle_api_claude": "",
    "outlook_client_id": "",
    # -- boites de messagerie (bandeau « Mes boites » de l'en-tete) --
    "gmail_adresse": "",
    "gmail_mot_de_passe": "",
    #: "" = jamais deconnecte, "1" = connecte, "0" = deconnecte volontairement.
    "gmail_connecte": "",
    "gmail_actif": "1",
    "outlook_actif": "1",
    # -- limite de date de la recherche dans les boites (AAAA-MM) --
    "recherche_depuis": "2023-09",
    # -- derniere recherche de factures (date locale + nombre trouve) --
    "derniere_recherche": "",
    "derniere_recherche_nombre": "",
    # -- ordre du tableau de TVA : "date" (calendrier) ou "total" (plus gros d'abord) --
    "tri_tva": "date",
}

#: Libelles lisibles utilises par l'interface.
LIBELLES: dict[str, str] = {
    "dossier_entree": "Dossier d'arrivée (factures à trier)",
    "dossier_archives": "Dossier de rangement (classé par fournisseur)",
    "fichier_suivi_excel": "Tableau Excel : Suivi général des factures",
    "fichier_tva_excel": "Tableau Excel : Calcul de la TVA",
    "dossier_comptable": "Dossier pour mon comptable",
}


class Reglages:
    """Lecture/ecriture des preferences utilisateur."""

    def __init__(
        self,
        chemin: Path | None = None,
        trousseau_cles: Trousseau | None = None,
    ) -> None:
        self.chemin = Path(chemin) if chemin else FICHIER_REGLAGES
        self._trousseau = (
            trousseau_cles
            if trousseau_cles is not None
            else trousseau.trousseau_par_defaut()
        )
        self._cles_systeme: dict[str, str] = {}
        self._donnees: dict[str, Any] = dict(DEFAUTS)
        self.charger()

    # -- persistance --------------------------------------------------------
    def charger(self) -> dict[str, Any]:
        donnees = dict(DEFAUTS)
        try:
            with self.chemin.open("r", encoding="utf-8") as flux:
                enregistrees = json.load(flux)
            if isinstance(enregistrees, dict):
                for cle, valeur in enregistrees.items():
                    if cle in DEFAUTS and isinstance(valeur, str):
                        donnees[cle] = valeur
        except FileNotFoundError:
            logger.info("Aucun reglage enregistre : valeurs par defaut utilisees.")
        except (json.JSONDecodeError, OSError) as exc:
            logger.warning("Fichier de reglages illisible (%s) : defauts appliques.", exc)

        self._cles_systeme = {}
        self._donnees = donnees
        if self._charger_cles_systeme():
            try:
                self.enregistrer()
            except OSError as exc:
                logger.warning(
                    "Fichier de reglages non mis a jour apres rangement des cles : %s", exc
                )
        return donnees

    def _ranger_dans_trousseau(self, nom: str, service: str, secret: str) -> bool:
        """Ecrit et verifie une cle dans le trousseau ; faux si indisponible."""
        if not self._trousseau.disponible:
            return False
        try:
            self._trousseau.ecrire(service, secret)
        except ErreurTrousseau as exc:
            logger.warning(
                "Trousseau du systeme indisponible pour la cle %s : "
                "solution de secours fichier utilisee (%s).",
                nom,
                exc,
            )
            return False
        return True

    def _charger_cles_systeme(self) -> bool:
        """Lit les cles du trousseau et migre celles du fichier.

        Renvoie vrai si le fichier doit etre reecrit sans les cles migrees.
        """
        if not self._trousseau.disponible:
            return False
        modifie = False
        for champ, service in SERVICES_TROUSSEAU.items():
            nom = NOMS_CLES[champ]
            valeur_fichier = str(self._donnees.get(champ) or "").strip()
            try:
                valeur_systeme = self._trousseau.lire(service)
            except ErreurTrousseau as exc:
                logger.warning(
                    "Trousseau du systeme indisponible pour la cle %s : "
                    "la valeur du fichier est conservee (%s).",
                    nom,
                    exc,
                )
                continue
            if valeur_fichier:
                if valeur_systeme == valeur_fichier:
                    self._cles_systeme[champ] = valeur_fichier
                    self._donnees[champ] = ""
                    modifie = True
                elif self._ranger_dans_trousseau(nom, service, valeur_fichier):
                    self._cles_systeme[champ] = valeur_fichier
                    self._donnees[champ] = ""
                    modifie = True
                    logger.info("Cle API %s rangee dans le trousseau du systeme.", nom)
            elif valeur_systeme and valeur_systeme.strip():
                self._cles_systeme[champ] = valeur_systeme.strip()
        return modifie

    def enregistrer(self) -> None:
        self.chemin.parent.mkdir(parents=True, exist_ok=True)
        temporaire = self.chemin.with_suffix(".json.tmp")
        with temporaire.open("w", encoding="utf-8") as flux:
            json.dump(self._donnees, flux, ensure_ascii=False, indent=2)
        os.replace(temporaire, self.chemin)
        # Le fichier peut contenir un mot de passe d'application Gmail :
        # lisible par le seul proprietaire du Mac, comme le jeton Outlook.
        try:
            os.chmod(self.chemin, 0o600)
        except OSError:
            logger.debug("Permissions du fichier de reglages non modifiables", exc_info=True)
        logger.info("Reglages enregistres dans %s", self.chemin.name)

    # -- acces --------------------------------------------------------------
    def get(self, cle: str, defaut: Any = "") -> Any:
        return self._donnees.get(cle, defaut)

    def definir(self, cle: str, valeur: str) -> None:
        if cle not in DEFAUTS:
            return
        if cle not in SERVICES_TROUSSEAU:
            self._donnees[cle] = valeur
            return
        texte = str(valeur or "").strip()
        if not texte:
            self._cles_systeme.pop(cle, None)
            self._donnees[cle] = ""
            if self._trousseau.disponible:
                try:
                    self._trousseau.supprimer(SERVICES_TROUSSEAU[cle])
                except ErreurTrousseau as exc:
                    logger.warning(
                        "Suppression de la cle %s dans le trousseau impossible : %s",
                        NOMS_CLES[cle],
                        exc,
                    )
            return
        if self._ranger_dans_trousseau(
            NOMS_CLES[cle], SERVICES_TROUSSEAU[cle], texte
        ):
            self._cles_systeme[cle] = texte
            self._donnees[cle] = ""
        else:
            self._cles_systeme.pop(cle, None)
            self._donnees[cle] = texte

    def definir_ia(self, fournisseur: str, cle_api: str) -> None:
        """Memorise le fournisseur d'IA et sa cle (sans ecraser par du vide)."""
        fournisseur = (fournisseur or "gemini").strip().lower()
        if fournisseur not in ("gemini", "claude"):
            fournisseur = "gemini"
        self._donnees["fournisseur_ia"] = fournisseur
        texte = (cle_api or "").strip()
        if texte:
            self.definir("cle_api" if fournisseur == "gemini" else "cle_api_claude", texte)
        self.enregistrer()

    def cle_pour(self, fournisseur: str | None = None) -> str:
        fournisseur = (fournisseur or self.get("fournisseur_ia", "gemini")).lower()
        champ = "cle_api_claude" if fournisseur == "claude" else "cle_api"
        valeur = self._cles_systeme.get(champ, "").strip()
        if valeur:
            return valeur
        valeur = str(self._donnees.get(champ) or "").strip()
        if valeur:
            return valeur
        if champ == "cle_api":
            return get_gemini_api_key().strip()
        return ""
    # -- Gmail --------------------------------------------------------------
    def gmail_identifiants(self) -> tuple[str, str]:
        """Adresse et mot de passe d'application Gmail (saisis, sinon `.env`)."""
        adresse = str(self._donnees.get("gmail_adresse") or "").strip()
        mot_de_passe = str(self._donnees.get("gmail_mot_de_passe") or "").strip()
        if adresse and mot_de_passe:
            return adresse, mot_de_passe
        from src.config import get_gmail_identifiants

        return get_gmail_identifiants()

    def definir_gmail(self, adresse: str, mot_de_passe: str, connecte: bool) -> None:
        """Memorise la boite Gmail apres une connexion verifiee."""
        self._donnees["gmail_adresse"] = (adresse or "").strip()
        if (mot_de_passe or "").strip():
            self._donnees["gmail_mot_de_passe"] = (mot_de_passe or "").strip()
        self._donnees["gmail_connecte"] = "1" if connecte else "0"
        if connecte:
            self._donnees["gmail_actif"] = "1"
        self.enregistrer()

    def oublier_gmail(self) -> None:
        """Deconnecte Gmail : l'adresse et le mot de passe sont effaces."""
        self._donnees["gmail_adresse"] = ""
        self._donnees["gmail_mot_de_passe"] = ""
        self._donnees["gmail_connecte"] = "0"
        self._donnees["gmail_actif"] = "0"
        self.enregistrer()

    def gmail_connecte(self) -> bool:
        """Vrai si une adresse et un mot de passe existent et ne sont pas oublies."""
        adresse, mot_de_passe = self.gmail_identifiants()
        if not (adresse and mot_de_passe):
            return False
        return self._donnees.get("gmail_connecte") != "0"

    # -- boites actives ou en pause -----------------------------------------
    def boite_active(self, nom: str) -> bool:
        """Vrai si la boite doit etre interrogee pendant le tri."""
        if nom == "gmail":
            return self._donnees.get("gmail_actif") == "1" and self.gmail_connecte()
        if nom == "outlook":
            from src import outlook_fetcher

            return self._donnees.get("outlook_actif") == "1" and outlook_fetcher.est_connecte()
        return False

    def definir_boite_active(self, nom: str, actif: bool) -> None:
        """Met une boite en pause (false) ou la reactive (true)."""
        if nom == "gmail":
            self._donnees["gmail_actif"] = "1" if actif else "0"
        elif nom == "outlook":
            self._donnees["outlook_actif"] = "1" if actif else "0"
        else:
            return
        self.enregistrer()

    # -- limite de date de la recherche dans les boites ----------------------
    def recherche_depuis(self) -> str:
        """Mois plancher de la recherche ("2023-09" = septembre 2023)."""
        valeur = str(self._donnees.get("recherche_depuis") or "").strip()
        return valeur if re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", valeur) else ""

    # -- ordre du tableau de TVA ---------------------------------------------
    def tri_tva(self) -> str:
        """Ordre choisi pour le tableau de TVA : « date » ou « total »."""
        valeur = str(self._donnees.get("tri_tva") or "date").strip().lower()
        return valeur if valeur in ("date", "total") else "date"

    def definir_tri_tva(self, valeur: str) -> None:
        """Retient l'ordre du tableau de TVA d'une ouverture a l'autre."""
        texte = (valeur or "").strip().lower()
        if texte not in ("date", "total"):
            return
        self._donnees["tri_tva"] = texte
        self.enregistrer()

    def definir_recherche_depuis(self, valeur: str) -> None:
        """Memorise la limite de date ; le reglage n'est jamais efface par erreur."""
        texte = (valeur or "").strip()
        if not re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", texte):
            return
        self._donnees["recherche_depuis"] = texte
        self.enregistrer()

    # -- derniere recherche de factures --------------------------------------
    def noter_recherche(self, nombre: int) -> None:
        """Retient la date et le nombre de factures de la derniere recherche."""
        from datetime import datetime

        self._donnees["derniere_recherche"] = datetime.now().isoformat(timespec="seconds")
        self._donnees["derniere_recherche_nombre"] = str(int(nombre))
        self.enregistrer()

    def effacer_derniere_recherche(self) -> None:
        """Oublie la derniere recherche (apres une remise a zero)."""
        self._donnees["derniere_recherche"] = ""
        self._donnees["derniere_recherche_nombre"] = ""
        self.enregistrer()

    # -- Outlook ------------------------------------------------------------
    def client_outlook(self) -> str:
        """Identifiant d'application Outlook : reglage de l'interface, sinon .env."""
        return str(self._donnees.get("outlook_client_id") or "").strip() or get_outlook_client_id()

    def definir_client_outlook(self, identifiant: str) -> None:
        self._donnees["outlook_client_id"] = (identifiant or "").strip()
        self.enregistrer()

    # -- chemins ------------------------------------------------------------
    def chemin_absolu(self, cle: str) -> Path:
        """Resout un reglage de type chemin par rapport a la racine du projet."""
        valeur = str(self._donnees.get(cle) or DEFAUTS.get(cle) or "").strip()
        chemin = Path(valeur).expanduser()
        return chemin if chemin.is_absolute() else (RACINE / chemin)

    def copie_sauvegardes(self) -> Path | None:
        """Dossier choisi pour copier les sauvegardes, ou None."""
        valeur = str(self._donnees.get("dossier_copie_sauvegardes") or "").strip()
        if not valeur:
            return None
        chemin = Path(valeur).expanduser()
        return chemin if chemin.is_absolute() else (RACINE / chemin)

    def chemins(self) -> Chemins:
        return Chemins(
            entree=self.chemin_absolu("dossier_entree"),
            archives=self.chemin_absolu("dossier_archives"),
            suivi_xlsx=self.chemin_absolu("fichier_suivi_excel"),
            tva_xlsx=self.chemin_absolu("fichier_tva_excel"),
            comptable=self.chemin_absolu("dossier_comptable"),
            copie_sauvegardes=self.copie_sauvegardes(),
        )

    # -- etat pour l'interface ---------------------------------------------
    def etat_interface(self) -> dict[str, Any]:
        """Donnees envoyees a l'interface (aucune valeur technique)."""
        fournisseur = str(self.get("fournisseur_ia", "gemini")).lower()
        cle = self.cle_pour(fournisseur)
        return {
            "dossier_entree": str(self.chemin_absolu("dossier_entree")),
            "dossier_archives": str(self.chemin_absolu("dossier_archives")),
            "fichier_suivi_excel": str(self.chemin_absolu("fichier_suivi_excel")),
            "fichier_tva_excel": str(self.chemin_absolu("fichier_tva_excel")),
            "dossier_comptable": str(self.chemin_absolu("dossier_comptable")),
            "dossier_copie_sauvegardes": str(self.copie_sauvegardes() or ""),
            "fournisseur_ia": fournisseur,
            "outlook_client_id": self.client_outlook(),
            "outlook_configure": bool(self.client_outlook()),
            "gmail_adresse": self.gmail_identifiants()[0],
            "gmail_connecte": self.gmail_connecte(),
            "gmail_actif": self._donnees.get("gmail_actif") == "1",
            "recherche_depuis": self.recherche_depuis(),
            "derniere_recherche": str(self._donnees.get("derniere_recherche") or ""),
            "derniere_recherche_nombre": str(self._donnees.get("derniere_recherche_nombre") or ""),
            "tri_tva": self.tri_tva(),
            "outlook_actif": self._donnees.get("outlook_actif") == "1",
            "cle_enregistree": bool(cle),
            # Une cle tres courte ne doit jamais etre affichee en clair :
            # seuls les quatre derniers caracteres d'une cle reelle sont montres.
            "cle_masquee": (("•" * 12) + cle[-4:]) if len(cle) >= 8 else ("•" * 8 if cle else ""),
            "libelles": LIBELLES,
        }
