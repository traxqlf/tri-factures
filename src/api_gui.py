"""API appelee par la page PyWebView.

Les fonctions de cette classe sont exposees a l'interface. Le demarrage de la
fenetre reste dans ``app_gui.py``.
"""

from __future__ import annotations

import json
import logging
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import unicodedata
import webbrowser
from datetime import date, datetime
from pathlib import Path
from typing import Any, cast

import webview

from src import (
    copies_numbers,
    corrections,
    doublons,
    ecriture_atomique,
    excel_manager,
    export_comptable,
    fichiers,
    gmail_fetcher,
    import_excel,
    mails_ignores,
    outlook_fetcher,
    paiements,
    permissions,
    pipeline,
    planificateur,
    reinitialisation,
    relances,
    sauvegarde,
    securite_chemins,
    tva,
    validation,
    verification_pdf,
)
from src.config import PORTAL_AGIRIS, RACINE, SAUVEGARDES_DIR, Chemins
from src.database import BaseFactures, FactureEnBase
from src.settings import Reglages
from src.verrou import Verrou, VerrouOccupe

logger = logging.getLogger("interface")

CLES_CHEMIN = (
    "dossier_entree",
    "dossier_archives",
    "fichier_suivi_excel",
    "fichier_tva_excel",
)
CLES_COPIE_SAUVEGARDES = "dossier_copie_sauvegardes"
EXTENSIONS_ACCEPTEES = {".pdf", ".zip"}


class Api:
    """Fonctions exposees a la page web (appelees depuis l'interface)."""

    def __init__(self) -> None:
        self.reglages = Reglages()
        self._fenetre: webview.Window | None = None
        self._en_cours = False
        self._verrou = threading.Lock()
        self._arret: threading.Event | None = None
        self._outlook_en_cours = False
        self._outlook_lien = ""
        self._derniere_restauration: Path | None = None
        self._page_prete = False
        self._resultats_copie_en_attente: list[dict[str, Any]] = []
        self._verrou_copies = threading.Lock()
        sauvegarde.definir_notificateur_copie(self._sur_resultat_copie)

    # -- plomberie ----------------------------------------------------------
    def attacher(self, fenetre: webview.Window) -> None:
        self._fenetre = fenetre

    def _verrou_resultats_copie(self) -> threading.Lock:
        """Verrou du tampon, cree a la demande pour les tests sans __init__."""
        verrou = getattr(self, "_verrou_copies", None)
        if verrou is None:
            verrou = threading.Lock()
            self._verrou_copies = verrou
        return verrou

    def _sur_resultat_copie(self, resultat: dict[str, Any]) -> None:
        """Affiche le resultat d'une copie, ou le garde jusqu'a la page prete."""
        if self._fenetre is None or not getattr(self, "_page_prete", False):
            with self._verrou_resultats_copie():
                if self._fenetre is None or not getattr(self, "_page_prete", False):
                    self._resultats_copie_en_attente = getattr(
                        self, "_resultats_copie_en_attente", []
                    )
                    self._resultats_copie_en_attente.append(resultat)
                    return
        self._pousser("copieSauvegarde", resultat)

    def _afficher_copies_en_attente(self) -> None:
        """Rejoue les resultats arrives avant que la page ne soit prete."""
        with self._verrou_resultats_copie():
            resultats = getattr(self, "_resultats_copie_en_attente", [])
            self._resultats_copie_en_attente = []
        for resultat in resultats:
            self._pousser("copieSauvegarde", resultat)

    def fermer(self) -> None:
        """Laisse finir les copies avant de fermer, sans attendre la page.

        La page ne recoit plus de resultat pendant cette attente : le fil de
        copie ne doit jamais attendre la fenetre qui est en train de fermer.
        """
        sauvegarde.definir_notificateur_copie(None)
        self._page_prete = False
        try:
            sauvegarde.attendre_copies()
        except Exception:
            logger.exception("Attente des copies a la fermeture impossible")

    def _pousser(self, fonction: str, charge: dict[str, Any]) -> None:
        """Appelle une fonction JavaScript de la page."""
        if self._fenetre is None:
            return
        try:
            donnees = json.dumps(charge, ensure_ascii=False)
            self._fenetre.evaluate_js(f"window.{fonction} && window.{fonction}({donnees});")
        except Exception:  # fenetre fermee ou page en cours de chargement
            logger.debug("Notification %s impossible", fonction, exc_info=True)

    def _chemins_surs(self) -> Chemins:
        """Reglages courant, valides avant toute ecriture ou tout deplacement."""
        chemins = self.reglages.chemins()
        securite_chemins.verifier_chemins_travail(chemins)
        return chemins

    def _etat(self) -> dict[str, Any]:
        try:
            self._chemins_surs()
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Etat refuse : %s", exc)
            return {
                "reglages": self.reglages.etat_interface(),
                "fichiers": 0,
                "en_cours": self._en_cours,
                "tableaux": {
                    "nombre": 0,
                    "factures": [],
                    "tva_mois": [],
                    "totaux": {"ht": 0.0, "tva": 0.0, "ttc": 0.0},
                },
                "bilan": {"factures": 0, "doublons": 0, "a_verifier": 0},
                "a_valider": 0,
                "mails_ignores": 0,
                "avertissements_factures": [],
                "gmail": {
                    "gmail_connecte": self.reglages.gmail_connecte(),
                    "gmail_adresse": self.reglages.gmail_identifiants()[0],
                    "gmail_actif": self.reglages.boite_active("gmail"),
                },
                "outlook": {
                    **outlook_fetcher.etat_interface(),
                    "outlook_actif": self.reglages.boite_active("outlook"),
                },
                "auto": planificateur.etat(),
                "sauvegarde": sauvegarde.etat(),
                "relances": [],
                "ressemblances": [],
                "paiements": {"total": 0, "montant_total": 0.0, "factures": []},
                "message": str(exc),
            }
        tableaux = self.resume_tableaux()
        return {
            "reglages": self.reglages.etat_interface(),
            "fichiers": self.compter_fichiers(),
            "en_cours": self._en_cours,
            "tableaux": tableaux,
            "bilan": self._bilan_actuel(tableaux),
            "a_valider": self._compter_a_valider(),
            "mails_ignores": self._compter_mails_ignores(),
            "avertissements_factures": self._avertissements_factures(),
            "gmail": {
                "gmail_connecte": self.reglages.gmail_connecte(),
                "gmail_adresse": self.reglages.gmail_identifiants()[0],
                "gmail_actif": self.reglages.boite_active("gmail"),
            },
            "outlook": {
                **outlook_fetcher.etat_interface(),
                "outlook_actif": self.reglages.boite_active("outlook"),
            },
            "auto": planificateur.etat(),
            "sauvegarde": sauvegarde.etat(),
            "relances": relances.analyser(self.reglages.chemins()),
            "ressemblances": doublons.analyser(self.reglages.chemins()),
            "paiements": paiements.analyser(self.reglages.chemins()),
        }

    # -- compteurs affiches en haut des resultats ----------------------------
    @staticmethod
    def _compter_pdf(dossier: Path, exclus: set[str] | None = None) -> int:
        """Nombre de factures PDF presentes dans un dossier (hors notices .txt)."""
        exclus = exclus or set()
        try:
            return sum(
                1
                for fichier in dossier.iterdir()
                if fichier.is_file()
                and fichier.suffix.lower() == ".pdf"
                and fichier.name not in exclus
            )
        except OSError:
            logger.debug("Dossier illisible : %s", dossier, exc_info=True)
            return 0

    def _bilan_actuel(self, tableaux: dict[str, Any]) -> dict[str, int]:
        """Chiffres reels sans attendre un tri : factures enregistrees,
        doublons ecartes, PDF restes a verifier hors factures a valider."""
        chemins = self.reglages.chemins()
        try:
            en_attente = BaseFactures(chemins.base_db).noms_pdf_a_valider()
        except Exception:
            logger.debug("Lecture des factures a valider impossible", exc_info=True)
            en_attente = set()
        return {
            "factures": int(tableaux.get("nombre", 0)),
            "doublons": self._compter_pdf(chemins.doublons),
            "a_verifier": self._compter_pdf(chemins.a_verifier, en_attente),
        }

    def _compter_a_valider(self) -> int:
        """Nombre de factures qui attendent une decision humaine."""
        try:
            return BaseFactures(self.reglages.chemins().base_db).compter_a_valider()
        except Exception:
            logger.debug("Compteur des factures a valider illisible", exc_info=True)
            return 0

    def _mails_ignores_publics(self) -> list[dict[str, Any]]:
        """Mails avec un PDF non retenu, des deux boites, du plus recent au plus ancien."""
        mails: list[dict[str, Any]] = []
        for module in (gmail_fetcher, outlook_fetcher):
            try:
                mails.extend(module.lister_mails_ignores())
            except Exception:
                logger.debug("Liste des mails avec PDF non retenus illisible", exc_info=True)
        mails.sort(
            key=lambda mail: (str(mail.get("date") or ""), str(mail.get("cle") or "")),
            reverse=True,
        )
        return mails

    def _compter_mails_ignores(self) -> int:
        return len(self._mails_ignores_publics())

    # -- ce que contiennent deja les tableaux -------------------------------
    def resume_tableaux(self) -> dict[str, Any]:
        """Totaux, dernieres factures et TVA par mois, lus dans les tableaux.

        Cette lecture alimente l'affichage des noms de fournisseurs et des
        totaux des l'ouverture de l'application, sans relancer de tri.
        """
        from src.database import BaseFactures

        vide: dict[str, Any] = {
            "nombre": 0,
            "factures": [],
            "tva_mois": [],
            "totaux": {"ht": 0.0, "tva": 0.0, "ttc": 0.0},
        }
        try:
            base = BaseFactures(self.reglages.chemins().base_db)
            factures = base.toutes_les_factures()
            ventilation = list(base.iter_ventilation())
        except Exception:
            logger.debug("Lecture des tableaux impossible", exc_info=True)
            return vide
        if not factures:
            return vide

        def signe(facture: Any) -> float:
            return -1.0 if facture.type == "AVOIR" else 1.0

        totaux = {
            "ht": round(sum(signe(f) * f.montant_ht for f in factures), 2),
            "tva": round(sum(signe(f) * f.montant_tva_total for f in factures), 2),
            "ttc": round(sum(signe(f) * f.montant_ttc for f in factures), 2),
        }

        recentes = sorted(
            factures,
            key=lambda f: (f.date_facture, f.fournisseur_normalise, f.numero_facture),
            reverse=True,
        )
        lignes = [
            {
                "date": facture.date_facture,
                "fournisseur": facture.fournisseur,
                "numero": facture.numero_facture,
                "type": facture.type,
                "montant_ttc": round(signe(facture) * facture.montant_ttc, 2),
            }
            for facture in recentes[:25]
        ]

        cumul_mois: dict[str, dict[str, float]] = {}
        for mois, _taux, base_ht, montant_tva in ventilation:
            cumul = cumul_mois.setdefault(mois, {"base": 0.0, "tva": 0.0})
            cumul["base"] += base_ht
            cumul["tva"] += montant_tva

        # Nombre de factures enregistrees chaque mois (on compte les factures,
        # pas les lignes de TVA : une facture peut avoir plusieurs taux) et
        # fournisseurs concernes, pour que l'utilisateur reconnaisse le mois.
        nb_par_mois: dict[str, int] = {}
        fournisseurs_par_mois: dict[str, dict[str, str]] = {}
        for facture in factures:
            cle = facture.date_facture[:7]
            nb_par_mois[cle] = nb_par_mois.get(cle, 0) + 1
            noms = fournisseurs_par_mois.setdefault(cle, {})
            noms.setdefault(facture.fournisseur.strip().casefold(), facture.fournisseur.strip())

        tva_mois = [
            {
                "mois": mois,
                "base": round(valeurs["base"], 2),
                "tva": round(valeurs["tva"], 2),
                "ttc": round(valeurs["base"] + valeurs["tva"], 2),
                "nombre": nb_par_mois.get(mois, 0),
                "fournisseurs": sorted(fournisseurs_par_mois.get(mois, {}).values()),
            }
            # Du plus recent au plus ancien, comme la liste des factures.
            for mois, valeurs in sorted(cumul_mois.items(), reverse=True)
        ]

        return {
            "nombre": len(factures),
            "factures": lignes,
            "tva_mois": tva_mois,
            "totaux": totaux,
        }

    # -- copies Numbers -----------------------------------------------------
    def exporter_numbers(self) -> dict[str, Any]:
        """Recopie les deux classeurs Excel en fichiers Numbers (Mac uniquement)."""
        try:
            chemins = self._chemins_surs()
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Export Numbers refuse : %s", exc)
            return {"ok": False, "message": str(exc)}
        try:
            copies_numbers.exporter(chemins)
        except Exception as exc:
            logger.warning("Export Numbers impossible : %s", exc)
            return {
                "ok": False,
                "message": "Les copies Numbers n'ont pas pu être mises à jour.",
            }
        return {"ok": True, "message": ""}

    # -- etape 1 : dossiers et fichiers -------------------------------------
    def etat_initial(self) -> dict[str, Any]:
        """Etat envoye au demarrage de l'interface."""
        logger.info("Interface initialisee : %d fichier(s) en attente.", self.compter_fichiers())
        if self._fenetre is not None and not getattr(self, "_page_prete", False):
            self._page_prete = True
            self._afficher_copies_en_attente()
        return self._etat()

    def choisir_dossier(self, cle: str) -> dict[str, Any]:
        """Ouvre le selecteur natif de dossier pour un reglage donne."""
        if cle not in CLES_CHEMIN and cle != CLES_COPIE_SAUVEGARDES:
            return self._etat()
        if self._fenetre is None:
            return self._etat()
        if cle == CLES_COPIE_SAUVEGARDES:
            actuel = self.reglages.copie_sauvegardes()
            depart = actuel if actuel and actuel.is_dir() else Path.home()
        else:
            actuel = self.reglages.chemin_absolu(cle)
            depart = actuel if actuel.is_dir() else actuel.parent
        try:
            choix = self._fenetre.create_file_dialog(
                webview.FileDialog.FOLDER,
                directory=str(depart if depart.exists() else RACINE),
            )
        except Exception:
            logger.exception("Selecteur de dossier indisponible")
            return self._etat()

        if choix:
            retenu = choix[0]
            if cle == "dossier_copie_sauvegardes":
                try:
                    sauvegarde.verifier_destination_copie(
                        retenu, chemins=self.reglages.chemins()
                    )
                except ValueError as exc:
                    logger.warning("Dossier de copie refuse : %s", exc)
                    etat = self._etat()
                    etat["message"] = str(exc)
                    return etat
            ancien = self.reglages.get(cle)
            self.reglages.definir(cle, retenu)
            try:
                securite_chemins.verifier_chemins_travail(self.reglages.chemins())
            except securite_chemins.CheminDangereux as exc:
                self.reglages.definir(cle, ancien)
                logger.warning("Dossier refuse pour %s : %s", cle, exc)
                etat = self._etat()
                etat["message"] = str(exc)
                return etat
            self.reglages.enregistrer()
            self.reglages.chemins().creer()
            logger.info("Dossier choisi pour %s : %s", cle, retenu)
        return self._etat()

    def oublier_copie_sauvegardes(self) -> dict[str, Any]:
        """Arrete la copie des sauvegardes vers un dossier externe."""
        self.reglages.definir("dossier_copie_sauvegardes", "")
        self.reglages.enregistrer()
        return {"ok": True, "etat": self._etat()}

    def choisir_fichier(self, cle: str) -> dict[str, Any]:
        """Ouvre le selecteur natif pour un classeur Excel."""
        if cle not in CLES_CHEMIN or self._fenetre is None:
            return self._etat()
        actuel = self.reglages.chemin_absolu(cle)
        try:
            choix = self._fenetre.create_file_dialog(
                webview.FileDialog.OPEN,
                directory=str(actuel.parent if actuel.parent.exists() else RACINE),
                allow_multiple=False,
                file_types=("Tableau Excel (*.xlsx)",),
            )
        except Exception:
            logger.exception("Selecteur de fichier indisponible")
            return self._etat()

        if choix:
            retenu = choix[0]
            ancien = self.reglages.get(cle)
            self.reglages.definir(cle, retenu)
            try:
                securite_chemins.verifier_chemins_travail(self.reglages.chemins())
            except securite_chemins.CheminDangereux as exc:
                self.reglages.definir(cle, ancien)
                logger.warning("Classeur refuse pour %s : %s", cle, exc)
                etat = self._etat()
                etat["message"] = str(exc)
                return etat
            self.reglages.enregistrer()
            self.reglages.chemins().creer()
            logger.info("Classeur choisi pour %s : %s", cle, retenu)
        return self._etat()

    def ouvrir_element(self, cle: str) -> bool:
        """Ouvre un dossier dans le Finder/Explorateur ou un fichier dans Excel."""
        try:
            cible = self._cible_ouverture(cle)
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Ouverture refusee : %s", exc)
            return False
        return self._ouvrir(cible)

    def ouvrir_a_verifier(self) -> bool:
        try:
            return self._ouvrir(self._chemins_surs().a_verifier)
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Ouverture refusee : %s", exc)
            return False

    def reessayer_a_verifier(self) -> dict[str, Any]:
        """Remet les PDF de « À vérifier » dans le dossier d'arrivée.

        Une facture peut y avoir échoué pour une raison passagère (coupure
        Internet, service d'IA indisponible). Sans ce bouton, elle restait
        bloquée là pour toujours : la recherche suivante ne la rapatrie pas.
        """
        if self._en_cours:
            return {
                "deplaces": 0,
                "message": "Un tri est déjà en cours : réessayez quand il aura fini.",
            }
        try:
            chemins = self._chemins_surs()
            entree = chemins.entree
            try:
                noms_en_attente = BaseFactures(chemins.base_db).noms_pdf_a_valider()
            except Exception:
                logger.debug("Lecture des factures a valider impossible", exc_info=True)
                noms_en_attente = set()
            with Verrou("operations"):
                entree.mkdir(parents=True, exist_ok=True)
                pdfs = sorted(chemins.a_verifier.glob("*.pdf"))
                deplaces = 0
                for pdf in pdfs:
                    # Une facture en attente de validation garde son PDF ici :
                    # la renvoyer au tri la ferait seulement passer en doublon.
                    if pdf.name in noms_en_attente:
                        continue
                    try:
                        shutil.move(str(pdf), str(fichiers.chemin_libre(entree, pdf.name)))
                    except OSError as exc:
                        logger.warning("Remise en attente impossible pour %s : %s", pdf.name, exc)
                        continue
                    # Le rapport d'anomalie decrit un echec deja traite : il n'a plus lieu d'etre.
                    pdf.with_name(pdf.stem + "_ANOMALIE.txt").unlink(missing_ok=True)
                    deplaces += 1
        except (VerrouOccupe, OSError, ValueError) as exc:
            logger.warning("Remise en attente impossible : %s", exc)
            message = (
                str(exc)
                if isinstance(exc, (VerrouOccupe, securite_chemins.CheminDangereux))
                else "Le dossier À vérifier n'a pas pu être lu."
            )
            return {"deplaces": 0, "message": message}

        logger.info("Remise en attente de %d facture(s) depuis À vérifier.", deplaces)
        return {"deplaces": deplaces, "etat": self._etat()}

    def _cible_ouverture(self, cle: str) -> Path:
        if cle == "a_verifier":
            return self._chemins_surs().a_verifier
        if cle == "sauvegardes":
            return SAUVEGARDES_DIR
        self._chemins_surs()
        chemin = self.reglages.chemin_absolu(cle)
        # Un classeur Excel pas encore cree : on ouvre son dossier.
        if not chemin.exists() and chemin.suffix.lower() == ".xlsx":
            return chemin.parent if chemin.parent.exists() else RACINE
        return chemin

    def _ouvrir(self, chemin: Path) -> bool:
        try:
            chemin.mkdir(parents=True, exist_ok=True) if chemin.suffix == "" else None
            if sys.platform == "darwin":
                subprocess.Popen(["open", str(chemin)])
            elif os.name == "nt":
                os.startfile(str(chemin))  # type: ignore[attr-defined]
            else:
                subprocess.Popen(["xdg-open", str(chemin)])
            return True
        except Exception:
            logger.exception("Ouverture impossible : %s", chemin)
            return False

    # -- etape 2 : depot des factures ---------------------------------------
    def compter_fichiers(self) -> int:
        dossier = self.reglages.chemin_absolu("dossier_entree")
        if not dossier.is_dir():
            return 0
        return sum(
            1
            for fichier in dossier.iterdir()
            if fichier.is_file() and fichier.suffix.lower() in EXTENSIONS_ACCEPTEES
        )

    def _copier(self, sources: list[str]) -> dict[str, Any]:
        """Copie les PDF/ZIP choisis dans le dossier d'arrivee."""
        try:
            dossier = self._chemins_surs().entree
            dossier.mkdir(parents=True, exist_ok=True)
        except (OSError, securite_chemins.CheminDangereux) as exc:
            logger.warning("Copie refusee : %s", exc)
            return {"ajoutes": 0, "ignores": 0, "message": str(exc)}

        ajoutes = 0
        ignores = 0
        for source_brute in sources or []:
            source = Path(source_brute)
            if not source.is_file() or source.suffix.lower() not in EXTENSIONS_ACCEPTEES:
                ignores += 1
                continue
            try:
                ecriture_atomique.copier_fichier(source, fichiers.chemin_libre(dossier, source.name))
                ajoutes += 1
            except OSError:
                logger.exception("Copie impossible : %s", source)
                ignores += 1
        logger.info("%d fichier(s) ajoute(s), %d ignore(s)", ajoutes, ignores)
        return {"ajoutes": ajoutes, "ignores": ignores}

    def ajouter_fichiers(self) -> dict[str, Any]:
        """Clic dans le cadre en pointilles : choisir des fichiers a ajouter."""
        if self._fenetre is None:
            return self._etat()
        try:
            dossier = self._chemins_surs().entree
            choix = self._fenetre.create_file_dialog(
                webview.FileDialog.OPEN,
                directory=str(dossier),
                allow_multiple=True,
                file_types=("Facture PDF ou archive ZIP (*.pdf;*.zip)",),
            )
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Ajout de fichiers refuse : %s", exc)
            etat = self._etat()
            etat["message"] = str(exc)
            return etat
        except Exception:
            logger.exception("Selecteur de fichiers indisponible")
            return self._etat()

        if choix:
            resultat = self._copier(list(choix))
            etat = self._etat()
            etat.update(resultat)
            return etat
        return self._etat()

    def ajouter_chemins(self, chemins: list[str]) -> dict[str, Any]:
        """Reception des fichiers deposes dans la zone (glisser-deposer)."""
        resultat = self._copier(list(chemins or []))
        etat = self._etat()
        etat.update(resultat)
        return etat

    def rafraichir(self) -> dict[str, Any]:
        return self._etat()

    # -- reglages de l'IA ---------------------------------------------------
    def enregistrer_ia(self, fournisseur: str, cle_api: str = "") -> dict[str, Any]:
        self.reglages.definir_ia(fournisseur, cle_api)
        logger.info("Fournisseur d'IA retenu : %s", self.reglages.get("fournisseur_ia"))
        return self._etat()

    # -- liens des fenetres d'explication -----------------------------------
    def ouvrir_lien(self, url: str) -> bool:
        """Ouvre un lien des explications dans le navigateur par defaut."""
        lien = (url or "").strip()
        if not lien.lower().startswith(("https://", "http://")):
            logger.warning("Lien refuse (adresse invalide) : %r", lien[:80])
            return False
        try:
            return bool(webbrowser.open(lien))
        except Exception:
            logger.exception("Ouverture de lien impossible")
            return False

    # -- boites de messagerie (bandeau « Mes boites ») ----------------------
    def connecter_gmail(self, adresse: str, mot_de_passe: str) -> dict[str, Any]:
        """Verifie la boite mail (Gmail, Orange, Wanadoo), puis la memorise."""
        adresse = (adresse or "").strip()
        mot_de_passe = (mot_de_passe or "").strip()
        if not adresse:
            return {
                "ok": False,
                "message": "Tapez votre adresse e-mail.",
                "etat": self._etat(),
            }
        if not mot_de_passe:
            # Champ laisse vide : on garde le mot de passe deja enregistre,
            # mais seulement si c'est la meme adresse.
            ancienne_adresse, ancien_mot_de_passe = self.reglages.gmail_identifiants()
            if adresse and adresse == ancienne_adresse:
                mot_de_passe = ancien_mot_de_passe
            else:
                return {
                    "ok": False,
                    "message": "Tapez le mot de passe de cette nouvelle adresse.",
                    "etat": self._etat(),
                }

        ok, message = gmail_fetcher.verifier_connexion(adresse, mot_de_passe)
        if ok:
            self.reglages.definir_gmail(adresse, mot_de_passe, connecte=True)
            logger.info("Boite mail connectee : %s", adresse)
        else:
            logger.info("Connexion refusee pour %s", adresse)
        return {"ok": ok, "message": message, "etat": self._etat()}

    def deconnecter_gmail(self) -> dict[str, Any]:
        """Oublie l'adresse et le mot de passe memorises."""
        self.reglages.oublier_gmail()
        logger.info("Boite mail deconnectee.")
        return self._etat()

    def definir_boite_active(self, nom: str, actif: bool) -> dict[str, Any]:
        """Curseur d'une boite : la met en pause ou la reactive."""
        self.reglages.definir_boite_active(str(nom), bool(actif))
        logger.info("Boite %s : %s", nom, "activee" if actif else "en pause")
        return self._etat()

    # -- boite Outlook ------------------------------------------------------
    def enregistrer_outlook(self, identifiant: str) -> dict[str, Any]:
        """Memorise l'identifiant d'application Microsoft saisi par l'utilisateur."""
        self.reglages.definir_client_outlook(identifiant)
        logger.info("Identifiant d'application Outlook enregistre.")
        return self._etat()

    def connecter_outlook(self) -> dict[str, Any]:
        """Demarre la connexion Outlook (code a taper sur la page Microsoft)."""
        if self._outlook_en_cours:
            return {
                "demarre": False,
                "message": "Une connexion est déjà en attente d'autorisation.",
            }
        try:
            code = outlook_fetcher.demander_code(self.reglages.client_outlook())
        except outlook_fetcher.OutlookNonConfigure:
            return {
                "demarre": False,
                "message": "Renseignez d'abord l'identifiant d'application Microsoft.",
            }
        except Exception as exc:
            logger.error("Demande de code Outlook impossible : %s", exc)
            return {"demarre": False, "message": str(exc)}

        self._outlook_en_cours = True
        self._outlook_lien = code["verification_uri"]
        self.ouvrir_lien_outlook()
        threading.Thread(
            target=self._attendre_outlook,
            args=(code, self.reglages.client_outlook()),
            daemon=True,
        ).start()
        logger.info("Connexion Outlook en attente d'autorisation.")
        return {
            "demarre": True,
            "code": code["user_code"],
            "lien": code["verification_uri"],
            "etat": self._etat(),
        }

    def _attendre_outlook(self, code: dict[str, Any], identifiant: str) -> None:
        try:
            jeton = outlook_fetcher.attendre_autorisation(code, identifiant)
            self.reglages.definir_boite_active("outlook", True)
            self._pousser(
                "outlookConnecte",
                {
                    "adresse": jeton.get("adresse", ""),
                    "message": "Votre boîte Outlook est connectée.",
                    "etat": self._etat(),
                },
            )
        except Exception as exc:
            logger.error("Connexion Outlook abandonnee : %s", exc)
            self._pousser("outlookEchec", {"message": str(exc), "etat": self._etat()})
        finally:
            self._outlook_en_cours = False

    def ouvrir_portail_agiris(self) -> bool:
        """Ouvre Agiris sur la page des factures recues, dans le navigateur.

        Aucun identifiant n'est transmis ni enregistre : c'est le navigateur de
        l'utilisateur qui se connecte, comme s'il avait tape l'adresse lui-meme.
        Il y telecharge l'export, puis le depose dans la fenetre.
        """
        try:
            ouvert = bool(webbrowser.open(PORTAL_AGIRIS))
        except Exception:
            logger.exception("Ouverture du portail Agiris impossible")
            return False
        logger.info("Portail Agiris ouvert dans le navigateur : %s", ouvert)
        return ouvert

    def ouvrir_lien_outlook(self) -> bool:
        """Ouvre la page Microsoft dans le navigateur par defaut."""
        lien = self._outlook_lien or "https://microsoft.com/devicelogin"
        try:
            return bool(webbrowser.open(lien))
        except Exception:
            logger.exception("Ouverture du navigateur impossible")
            return False

    def deconnecter_outlook(self) -> dict[str, Any]:
        outlook_fetcher.oublier_jeton()
        return self._etat()

    def dossiers_outlook(self) -> dict[str, Any]:
        """Liste les dossiers du courrier pour que l'utilisateur choisisse."""
        choisis = [dossier["id"] for dossier in outlook_fetcher.dossiers_surveilles()]
        try:
            dossiers = outlook_fetcher.dossiers_disponibles()
        except Exception as exc:  # jamais bloquant : un message suffit
            logger.error("Liste des dossiers Outlook impossible : %s", exc)
            return {
                "ok": False,
                "message": (
                    "Impossible de lire la liste de vos dossiers pour le moment. "
                    "Vérifiez qu'Outlook est connecté, puis réessayez."
                ),
                "dossiers": [],
                "choisis": choisis,
            }
        return {"ok": True, "message": "", "dossiers": dossiers, "choisis": choisis}

    def definir_dossiers_outlook(self, dossiers: Any) -> dict[str, Any]:
        """Memorise les dossiers du courrier a surveiller."""
        if not isinstance(dossiers, list) or not dossiers:
            return {
                "ok": False,
                "message": "Cochez au moins un dossier.",
                "etat": self._etat(),
            }
        outlook_fetcher.definir_dossiers_surveilles(dossiers)
        return {"ok": True, "message": "", "etat": self._etat()}

    # -- limite de date de la recherche dans les boites ---------------------
    def definir_tri_tva(self, valeur: str = "date") -> dict[str, Any]:
        """Retient l'ordre du tableau de TVA pour les prochaines ouvertures."""
        self.reglages.definir_tri_tva(str(valeur or ""))
        logger.info("Ordre du tableau de TVA : %s", self.reglages.tri_tva())
        return {"ok": True, "tri_tva": self.reglages.tri_tva()}

    def definir_recherche_depuis(self, valeur: str = "") -> dict[str, Any]:
        """Memorise le mois plancher de la recherche (« 2023-09 »).

        Une valeur vide ou illisible est ignoree : le reglage precedent reste
        en place, pour qu'une fausse manipulation ne remette pas la recherche
        a « toute la boite » sans que l'utilisateur l'ait demande.
        """
        self.reglages.definir_recherche_depuis(str(valeur or ""))
        logger.info("Limite de recherche : %s", self.reglages.recherche_depuis() or "toutes les dates")
        return self._etat()

    # -- tableau Excel deja tenu par le gerant ------------------------------
    def importer_tableau(self) -> dict[str, Any]:
        """Lit un tableau Excel existant et n'ajoute que les factures manquantes.

        Les colonnes sont reconnues par leur intitule ; une facture deja
        enregistree (meme fournisseur et meme numero) n'est jamais ajoutee deux
        fois. Les classeurs du logiciel sont ensuite reecrits avec l'ensemble.
        """
        if self._fenetre is None:
            return self._etat()
        try:
            chemins = self._chemins_surs()
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Import refuse : %s", exc)
            return {"ok": False, "message": str(exc), "etat": self._etat()}
        try:
            choix = self._fenetre.create_file_dialog(
                webview.FileDialog.OPEN,
                directory=str(RACINE),
                allow_multiple=False,
                file_types=("Tableau Excel (*.xlsx;*.xlsm)",),
            )
        except Exception:
            logger.exception("Selecteur de tableau indisponible")
            return self._etat()

        if not choix:
            return self._etat()

        try:
            with Verrou("operations"):
                bilan = import_excel.importer(Path(choix[0]), BaseFactures(chemins.base_db))
                if bilan.get("ajoutees"):
                    base = BaseFactures(chemins.base_db)
                    try:
                        excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
                        resultat_export = export_comptable.preparer(base, chemins)
                        alertes = [
                            str(alerte)
                            for alerte in cast(
                                list[object], resultat_export.get("avertissements", [])
                            )
                        ]
                        if alertes:
                            bilan["avertissements"] = alertes
                            bilan["avertissement"] = " ".join(alertes)
                    except Exception:
                        logger.exception("Tableaux non mis a jour apres import")
                        bilan["avertissement"] = (
                            "Les factures sont importées, mais les tableaux n'ont pas "
                            "pu être mis à jour. Fermez-les puis relancez un tri."
                        )
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Import refuse : %s", exc)
            return {"ok": False, "message": str(exc), "etat": self._etat()}
        except VerrouOccupe as exc:
            return {"ok": False, "message": str(exc), "etat": self._etat()}
        except Exception as exc:
            logger.exception("Import du tableau impossible")
            return {
                "ok": False,
                "message": f"Le tableau n'a pas pu être importé : {exc}",
                "etat": self._etat(),
            }

        return {"ok": True, "etat": self._etat(), "import": bilan}

    # -- remise a zero ------------------------------------------------------
    def reinitialiser_donnees(self) -> dict[str, Any]:
        """Sauvegarde tout puis remet l'application dans son etat de depart."""
        with self._verrou:
            if self._en_cours:
                return {
                    "ok": False,
                    "message": "Attendez la fin du tri en cours avant de repartir de zéro.",
                    "etat": self._etat(),
                }
            try:
                chemins = self._chemins_surs()
                with Verrou("operations"):
                    resultat = reinitialisation.reinitialiser(chemins)
            except (VerrouOccupe, OSError, ValueError, RuntimeError) as exc:
                logger.warning("Remise a zero refusee : %s", exc)
                return {
                    "ok": False,
                    "message": str(exc),
                    "etat": self._etat(),
                }
        self.reglages.effacer_derniere_recherche()
        logger.info(
            "Remise a zero demandee depuis l'interface : %s", resultat.get("nom_dossier", "")
        )
        etat = self._etat()
        etat["reinitialisation"] = resultat
        return {"ok": True, "message": "", "etat": etat, "reinitialisation": resultat}

    # -- recherche des factures dans les boites connectees ------------------
    def rechercher_factures(self) -> dict[str, Any]:
        """Va chercher les nouvelles factures dans les boites actives.

        Gmail puis Outlook, en lecture seule : rien n'est marque comme lu, rien
        n'est deplace. Les PDF trouves arrivent dans le dossier d'arrivee et le
        compteur de l'etape 2 se met a jour tout seul.
        """
        try:
            dossier = self._chemins_surs().entree
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Recherche refusee : %s", exc)
            return {
                "ok": False,
                "message": str(exc),
                "recuperes": 0,
                "etat": self._etat(),
            }
        actives = [nom for nom in ("gmail", "outlook") if self.reglages.boite_active(nom)]
        if not actives:
            return {
                "ok": False,
                "message": (
                    "Aucune boîte active : ouvrez « Mes boîtes », connectez Gmail ou "
                    "Outlook, puis vérifiez que son curseur est vert."
                ),
                "recuperes": 0,
                "etat": self._etat(),
            }

        recuperes: list[Path] = []
        problemes: list[str] = []

        depuis = self.reglages.recherche_depuis()

        try:
            with Verrou("operations"):
                if "gmail" in actives:
                    try:
                        recuperes.extend(gmail_fetcher.recuperer_factures(dossier, depuis=depuis))
                    except Exception as exc:  # jamais bloquant
                        logger.error("Recherche Gmail impossible : %s", exc)
                        problemes.append(f"Gmail : {exc}")

                if "outlook" in actives:
                    try:
                        recuperes.extend(outlook_fetcher.recuperer_factures(dossier, depuis=depuis))
                    except Exception as exc:  # jamais bloquant
                        logger.error("Recherche Outlook impossible : %s", exc)
                        problemes.append(f"Outlook : {exc}")
        except VerrouOccupe as exc:
            return {
                "ok": False,
                "message": str(exc),
                "recuperes": 0,
                "etat": self._etat(),
            }

        logger.info("Recherche de factures : %d fichier(s) recupere(s).", len(recuperes))
        if not problemes:
            # La date et le nombre restent affiches sous le bouton de recherche.
            self.reglages.noter_recherche(len(recuperes))

        if recuperes and problemes:
            message = (
                f"{len(recuperes)} nouvelle(s) facture(s) récupérée(s), mais "
                + " et ".join(problemes)
                + " Vérifiez la connexion dans « Mes boîtes », puis réessayez."
            )
        elif recuperes:
            message = (
                f"{len(recuperes)} nouvelle(s) facture(s) récupérée(s). "
                "Vous pouvez lancer le tri."
            )
        elif problemes:
            message = (
                "Impossible de lire " + " et ".join(problemes) + " "
                "Vérifiez la connexion dans « Mes boîtes », puis réessayez."
            )
        else:
            message = "Aucune nouvelle facture dans vos boîtes pour le moment."

        nb_ignores = self._compter_mails_ignores()
        if nb_ignores:
            sujet = (
                f"{nb_ignores} mails avec un PDF non retenu sont"
                if nb_ignores > 1
                else "1 mail avec un PDF non retenu est"
            )
            message += (
                f" {sujet} à récupérer à la main"
                " (bouton « Mails avec un PDF non retenu »)."
            )

        return {
            "ok": bool(recuperes),
            "message": message,
            "recuperes": len(recuperes),
            "mails_ignores": nb_ignores,
            "erreur": bool(problemes),
            "etat": self._etat(),
        }

    # -- mails avec un PDF non retenu (recuperation manuelle) --------------
    def lister_mails_ignores(self) -> dict[str, Any]:
        """Liste des mails avec un PDF non retenu par la recherche automatique."""
        try:
            self._chemins_surs()
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Liste des mails ignores refusee : %s", exc)
            return {"ok": False, "message": str(exc), "mails": [], "total": 0}
        mails = self._mails_ignores_publics()
        return {"ok": True, "mails": mails, "total": len(mails)}

    def _module_mail_ignore(self, cle: str) -> Any | None:
        """Module de la boite dont la liste contient ce mail."""
        for module in (gmail_fetcher, outlook_fetcher):
            if module.trouver_mail_ignore(cle) is not None:
                return module
        return None

    def _mail_absent(self) -> dict[str, Any]:
        return {
            "ok": False,
            "message": "Ce mail n'est plus dans la liste.",
            "mails": self._mails_ignores_publics(),
            "etat": self._etat(),
        }

    def recuperer_mail_ignore(self, cle: str) -> dict[str, Any]:
        """Recupere a la demande les PDF d'un mail de la liste, en lecture seule.

        Aucun mail n'est marque comme lu, deplace ou modifie dans la boite.
        """
        cle_propre = str(cle or "").strip()
        try:
            chemins = self._chemins_surs()
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Recuperation manuelle refusee : %s", exc)
            return {"ok": False, "message": str(exc), "etat": self._etat()}
        try:
            with Verrou("operations"):
                module = self._module_mail_ignore(cle_propre)
                if module is None:
                    return self._mail_absent()
                try:
                    fichiers = module.recuperer_mail_ignore(cle_propre, chemins.entree)
                except Exception as exc:
                    logger.warning("Recuperation manuelle d'un PDF impossible : %s", exc)
                    return {
                        "ok": False,
                        "message": str(exc) or "Le PDF n'a pas pu être récupéré.",
                        "mails": self._mails_ignores_publics(),
                        "etat": self._etat(),
                    }
        except VerrouOccupe as exc:
            return {"ok": False, "message": str(exc), "etat": self._etat()}

        if not fichiers:
            return {
                "ok": False,
                "message": "Aucun PDF n'a été récupéré.",
                "mails": self._mails_ignores_publics(),
                "etat": self._etat(),
            }
        noms = ", ".join(chemin.name for chemin in fichiers)
        if len(fichiers) == 1:
            message = f"PDF récupéré : {noms}. Vous pouvez lancer le tri."
        else:
            message = f"{len(fichiers)} PDF récupérés : {noms}. Vous pouvez lancer le tri."
        logger.info("PDF récupéré à la main : %s", noms)
        return {
            "ok": True,
            "message": message,
            "recuperes": len(fichiers),
            "mails": self._mails_ignores_publics(),
            "etat": self._etat(),
        }

    def retirer_mail_ignore(self, cle: str) -> dict[str, Any]:
        """Retire un mail de la liste des PDF non retenus.

        Le mail et le PDF dans la boite ne sont pas modifies : seule la ligne
        est effacee de la liste locale.
        """
        cle_propre = str(cle or "").strip()
        try:
            self._chemins_surs()
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Retrait d'un mail ignore refuse : %s", exc)
            return {"ok": False, "message": str(exc), "etat": self._etat()}
        try:
            with Verrou("operations"):
                module = self._module_mail_ignore(cle_propre)
                if module is None:
                    return self._mail_absent()
                if not mails_ignores.retirer(module.chemin_mails_ignores(), cle_propre):
                    return {
                        "ok": False,
                        "message": (
                            "Ce mail n'a pas pu être retiré de la liste. Vérifiez "
                            "l'espace disque, puis réessayez."
                        ),
                        "mails": self._mails_ignores_publics(),
                        "etat": self._etat(),
                    }
        except VerrouOccupe as exc:
            return {"ok": False, "message": str(exc), "etat": self._etat()}
        logger.info("Mail avec PDF non retenu retiré de la liste.")
        return {
            "ok": True,
            "message": "Mail retiré de la liste. Aucun mail n'a été modifié dans la boîte.",
            "mails": self._mails_ignores_publics(),
            "etat": self._etat(),
        }

    # -- etape 3 : lancer le tri -------------------------------------------
    def lancer_tri(self, simulation: bool = False) -> dict[str, Any]:
        """Lance le tri ; en mode simulation, rien n'est ecrit ni deplace."""
        try:
            self._chemins_surs()
        except securite_chemins.CheminDangereux as exc:
            logger.warning("Tri refuse : %s", exc)
            return {"demarre": False, "message": str(exc)}
        with self._verrou:
            if self._en_cours:
                return {"demarre": False, "message": "Un tri est déjà en cours."}
            self._en_cours = True
            arret = threading.Event()
            self._arret = arret

        threading.Thread(
            target=self._executer_tri, args=(bool(simulation), arret), daemon=True
        ).start()
        return {"demarre": True}

    def arreter_tri(self) -> dict[str, Any]:
        """Demande l'arret cooperatif du tri en cours.

        Le fichier deja en cours d'analyse va au bout : le tri s'arrete ensuite,
        avant le fichier suivant. Les factures deja rangees restent en place.
        """
        with self._verrou:
            if not self._en_cours or self._arret is None:
                return {
                    "arret": False,
                    "message": "Aucun tri n'est en cours.",
                }
            self._arret.set()
        logger.info("Arret du tri demande par l'utilisateur.")
        return {
            "arret": True,
            "message": (
                "Arrêt demandé. Le tri s'arrête après la facture en cours ; "
                "les factures déjà traitées restent enregistrées."
            ),
        }

    def _sur_evenement(self, evenement: pipeline.Evenement) -> None:
        self._pousser("surEvenement", evenement.__dict__)

    def _executer_tri(
        self, simulation: bool = False, arret: threading.Event | None = None
    ) -> None:
        try:
            bilan = pipeline.executer(
                # Les boites connectees (et laissees actives par leur curseur)
                # sont interrogees avant le tri, comme en ligne de commande.
                avec_gmail=self.reglages.boite_active("gmail"),
                avec_outlook=self.reglages.boite_active("outlook"),
                avec_ia=True,
                chemins=self.reglages.chemins(),
                fournisseur_ia=str(self.reglages.get("fournisseur_ia", "gemini")),
                cle_api=self.reglages.cle_pour(),
                suivi=self._sur_evenement,
                simulation=simulation,
                depuis=self.reglages.recherche_depuis(),
                arret=arret,
            )
            if not simulation:
                self.exporter_numbers()
            self._pousser("triTermine", bilan.en_dict())
        except VerrouOccupe as exc:
            logger.warning("Tri refuse : %s", exc)
            self._pousser("triErreur", {"message": str(exc)})
        except KeyboardInterrupt as exc:
            message = str(exc).strip() or (
                "Le tri a été interrompu. Vérifiez le dossier du comptable "
                "avant de le transmettre."
            )
            logger.warning("Tri interrompu : %s", message)
            self._pousser(
                "triErreur",
                {"message": message, "interruption": True},
            )
        except Exception as exc:  # l'interface doit rester utilisable
            logger.exception("Tri interrompu")
            self._pousser("triErreur", {"message": str(exc)})
        finally:
            with self._verrou:
                self._en_cours = False
                self._arret = None

    # -- tri automatique quotidien ------------------------------------------
    def activer_tri_auto(self, heure: int = 18, minute: int = 0) -> dict[str, Any]:
        """Prevoit le tri chaque jour a l'heure choisie (macOS, Windows)."""
        ok, message = planificateur.activer(heure, minute)
        logger.info("Activation du tri automatique : %s", message)
        return {"ok": ok, "message": message, "etat": self._etat()}

    def desactiver_tri_auto(self) -> dict[str, Any]:
        """Arrete le tri quotidien."""
        ok, message = planificateur.desactiver()
        logger.info("Arret du tri automatique : %s", message)
        return {"ok": ok, "message": message, "etat": self._etat()}

    # -- mes factures : recherche parmi celles deja rangees ------------------
    @staticmethod
    def _texte_recherche(valeur: str) -> str:
        """Minuscules sans accents, pour que « Societe » trouve « Société »."""
        decompose = unicodedata.normalize("NFKD", str(valeur or ""))
        sans_accents = "".join(c for c in decompose if not unicodedata.combining(c))
        return re.sub(r"[^a-z0-9]+", " ", sans_accents.lower()).strip()

    @staticmethod
    def _mois_francais(iso: str) -> str:
        """« 2026-11-05 » donne « novembre 2026 » (utile pour la recherche)."""
        try:
            moment = datetime.fromisoformat(str(iso))
        except (TypeError, ValueError):
            return ""
        mois = (
            "janvier", "février", "mars", "avril", "mai", "juin",
            "juillet", "août", "septembre", "octobre", "novembre", "décembre",
        )[moment.month - 1]
        return f"{mois} {moment.year}"

    def _factures_enregistrees(self) -> list[Any]:
        from src.database import BaseFactures

        try:
            return BaseFactures(self.reglages.chemins().base_db).toutes_les_factures()
        except Exception:
            logger.debug("Lecture des factures impossible", exc_info=True)
            return []

    @staticmethod
    def _date_courte(iso: str) -> str:
        """« 2026-02-03 » donne « 03/02/2026 » ; texte inchange si illisible."""
        try:
            return datetime.strptime(str(iso or ""), "%Y-%m-%d").strftime("%d/%m/%Y")
        except ValueError:
            return str(iso or "")

    @staticmethod
    def _taux_tva_texte(taux: float) -> str:
        return f"{taux:g} %".replace(".", ",")

    def _avertissements_factures(self) -> list[str]:
        """Signale les factures enregistrees dont un taux de TVA n'a pas de compte.

        Controle en lecture seule : aucune facture n'est modifiee
        automatiquement, l'utilisateur garde le controle depuis « Mes factures ».
        """
        try:
            factures = BaseFactures(self.reglages.chemins().base_db).toutes_les_factures()
        except Exception:
            logger.debug("Controle des taux de TVA enregistres impossible", exc_info=True)
            return [
                "Le contrôle des taux de TVA des factures enregistrées n'a pas pu être fait."
            ]
        alertes: list[str] = []
        for facture, taux_refuses in tva.factures_taux_sans_compte(factures):
            nom = str(facture.fournisseur or "Fournisseur")
            numero = str(facture.numero_facture or "sans numéro")
            date_texte = self._date_courte(str(facture.date_facture or ""))
            quand = f" du {date_texte}" if date_texte else ""
            if len(taux_refuses) == 1:
                taux_phrase = (
                    f"taux de TVA {self._taux_tva_texte(taux_refuses[0])} "
                    "sans compte comptable"
                )
            else:
                liste_taux = ", ".join(
                    self._taux_tva_texte(taux) for taux in taux_refuses
                )
                taux_phrase = f"taux de TVA sans compte comptable ({liste_taux})"
            alertes.append(
                f"Facture {nom} n° {numero}{quand} : {taux_phrase}. "
                "Elle peut bloquer l'export comptable ; vérifiez-la, corrigez son "
                "taux de TVA ou annulez-la dans « Mes factures »."
            )
        return alertes

    def _chemin_facture(self, archivage: str) -> Path | None:
        """Chemin du PDF range, uniquement s'il est bien dans le dossier prevu."""
        if not archivage:
            return None
        return fichiers.chemin_archive_valide(
            archivage, self.reglages.chemins().archives
        )

    @staticmethod
    def _lire_date_filtre(valeur: Any) -> str | None:
        """Date de filtre : vide reste vide, AAAA-MM-JJ ou JJ/MM/AAAA."""
        texte = str(valeur or "").strip()
        if not texte:
            return ""
        for forme in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
            try:
                return datetime.strptime(texte, forme).strftime("%Y-%m-%d")
            except ValueError:
                continue
        return None

    @classmethod
    def _criteres_filtres_factures(
        cls, filtres: dict[str, Any] | None
    ) -> tuple[dict[str, Any], str]:
        """Normalise les filtres de « Mes factures » ; retourne (criteres, erreur)."""
        source = filtres if isinstance(filtres, dict) else {}
        fournisseur = str(source.get("fournisseur") or "").strip()
        date_debut = cls._lire_date_filtre(source.get("date_debut"))
        if date_debut is None:
            return {}, "La date de début n'est pas correcte."
        date_fin = cls._lire_date_filtre(source.get("date_fin"))
        if date_fin is None:
            return {}, "La date de fin n'est pas correcte."
        if date_debut and date_fin and date_debut > date_fin:
            return {}, "La date de début doit être avant la date de fin."

        type_document = str(source.get("type_document") or "").strip().upper()
        if type_document not in ("", "FACTURE", "AVOIR"):
            return {}, "Le type de document choisi n'est pas correct."

        def lire_montant(cle: str, libelle: str) -> tuple[float | None, str]:
            brut = str(source.get(cle) or "").strip()
            if not brut:
                return None, ""
            texte = (
                brut.replace("\u00a0", "")
                .replace("\u202f", "")
                .replace(" ", "")
                .replace("€", "")
                .replace(",", ".")
            )
            message = (
                f"Le montant {libelle} n'est pas correct. Tapez par exemple 1 234,56."
            )
            try:
                valeur = float(texte)
            except ValueError:
                return None, message
            if not math.isfinite(valeur) or valeur < 0:
                return None, message
            return valeur, ""

        montant_min, erreur = lire_montant("montant_min", "minimum")
        if erreur:
            return {}, erreur
        montant_max, erreur = lire_montant("montant_max", "maximum")
        if erreur:
            return {}, erreur
        if (
            montant_min is not None
            and montant_max is not None
            and montant_min > montant_max
        ):
            return {}, "Le montant minimum doit être inférieur ou égal au montant maximum."

        pdf = str(source.get("pdf") or "").strip().lower()
        if pdf not in ("", "avec", "sans"):
            return {}, "Le filtre de présence du PDF n'est pas correct."
        return (
            {
                "fournisseur": fournisseur,
                "date_debut": date_debut,
                "date_fin": date_fin,
                "type_document": type_document,
                "montant_min": montant_min,
                "montant_max": montant_max,
                "pdf": pdf,
            },
            "",
        )

    @staticmethod
    def _fournisseurs_factures(factures: list[FactureEnBase]) -> list[str]:
        """Noms de fournisseurs proposes dans le filtre, tries sans tenir compte de la casse."""
        noms = {
            str(facture.fournisseur or "").strip()
            for facture in factures
            if str(facture.fournisseur or "").strip()
        }
        return sorted(noms, key=str.casefold)

    def _selectionner_factures(
        self, texte: str = "", filtres: dict[str, Any] | None = None
    ) -> tuple[list[tuple[FactureEnBase, bool]], str, list[FactureEnBase]]:
        """Applique la recherche texte et les filtres ; retourne la selection complete."""
        factures = self._factures_enregistrees()
        criteres, erreur = self._criteres_filtres_factures(filtres)
        if erreur:
            return [], erreur, factures
        mots = self._texte_recherche(texte).split()
        cible_fournisseur = self._texte_recherche(criteres["fournisseur"])
        aujourd = date.today()
        selection: list[tuple[FactureEnBase, bool]] = []

        for facture in reversed(factures):  # les plus recentes d'abord
            if cible_fournisseur:
                noms_facture = {
                    self._texte_recherche(facture.fournisseur),
                    self._texte_recherche(facture.fournisseur_brut),
                }
                if cible_fournisseur not in noms_facture:
                    continue
            est_avoir = facture.type == "AVOIR"
            date_facture = str(facture.date_facture or "")
            if criteres["date_debut"] or criteres["date_fin"]:
                if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", date_facture):
                    continue
                if criteres["date_debut"] and date_facture < criteres["date_debut"]:
                    continue
                if criteres["date_fin"] and date_facture > criteres["date_fin"]:
                    continue
            if criteres["type_document"]:
                type_facture = "AVOIR" if est_avoir else "FACTURE"
                if type_facture != criteres["type_document"]:
                    continue
            montant_ttc = float(facture.montant_ttc)
            if (
                criteres["montant_min"] is not None
                and montant_ttc < criteres["montant_min"]
            ):
                continue
            if (
                criteres["montant_max"] is not None
                and montant_ttc > criteres["montant_max"]
            ):
                continue

            a_pdf: bool | None = None
            if criteres["pdf"]:
                a_pdf = self._chemin_facture(facture.fichier_archive) is not None
                if criteres["pdf"] == "avec" and not a_pdf:
                    continue
                if criteres["pdf"] == "sans" and a_pdf:
                    continue

            if mots:
                montant = f"{facture.montant_ttc:.2f}".replace(".", ",")
                statut = paiements.statut(facture, aujourd)
                libelle_statut = (
                    "avoir"
                    if est_avoir
                    else {
                        "payee": "payee",
                        "en_retard": "en retard a payer",
                        "a_payer": "a payer",
                    }.get(statut, "a payer")
                )
                champs = self._texte_recherche(
                    " ".join(
                        (
                            facture.fournisseur,
                            facture.numero_facture,
                            facture.date_facture,
                            self._mois_francais(facture.date_facture),
                            facture.date_echeance,
                            self._mois_francais(facture.date_echeance),
                            self._date_courte(facture.date_echeance),
                            facture.date_paiement,
                            self._date_courte(facture.date_paiement),
                            montant,
                            "facture" if not est_avoir else "avoir",
                            libelle_statut,
                        )
                    )
                )
                if not all(mot in champs for mot in mots):
                    continue
            if a_pdf is None:
                a_pdf = self._chemin_facture(facture.fichier_archive) is not None
            selection.append((facture, a_pdf))
        return selection, "", factures

    def rechercher_dans_mes_factures(
        self, texte: str = "", filtres: dict[str, Any] | None = None
    ) -> dict[str, Any]:
        """Liste les factures enregistrees qui correspondent a la recherche et aux filtres."""
        selection, erreur, factures = self._selectionner_factures(texte, filtres)
        fournisseurs = self._fournisseurs_factures(factures)
        if erreur:
            return {
                "total": len(factures),
                "total_filtres": 0,
                "resultats": [],
                "tronque": False,
                "fournisseurs": fournisseurs,
                "erreur": erreur,
            }

        aujourd = date.today()
        resultats: list[dict[str, Any]] = []
        for facture, a_pdf in selection[:80]:
            est_avoir = facture.type == "AVOIR"
            statut = paiements.statut(facture, aujourd)
            resultats.append(
                {
                    "id": facture.id,
                    "date": facture.date_facture,
                    "fournisseur": facture.fournisseur,
                    "numero": facture.numero_facture,
                    "montant": round(-facture.montant_ttc if est_avoir else facture.montant_ttc, 2),
                    "avoir": est_avoir,
                    "a_pdf": a_pdf,
                    "taux_sans_compte": tva.taux_sans_compte(facture.ventilation),
                    "date_echeance": facture.date_echeance,
                    "date_paiement": facture.date_paiement,
                    "payee": statut == "payee",
                    "en_retard": statut == "en_retard",
                    "jours_retard": paiements.jours_retard(facture, aujourd),
                    "statut": statut,
                }
            )
        return {
            "total": len(factures),
            "total_filtres": len(selection),
            "resultats": resultats,
            "tronque": len(selection) > 80,
            "fournisseurs": fournisseurs,
        }

    def exporter_selection_factures(
        self,
        texte: str = "",
        filtres: dict[str, Any] | None = None,
        chemin: str = "",
    ) -> dict[str, Any]:
        """Exporte en Excel toutes les factures qui correspondent a la selection."""
        try:
            self._chemins_surs()
            with Verrou("operations"):
                selection, erreur, _factures = self._selectionner_factures(texte, filtres)
                if erreur:
                    return {"ok": False, "annule": False, "message": erreur}
                if not selection:
                    return {
                        "ok": False,
                        "annule": False,
                        "message": "Aucune facture ne correspond à cette sélection.",
                    }
                destination: Path | None = None
                chemin_demande = str(chemin or "").strip()
                if chemin_demande:
                    destination = Path(chemin_demande).expanduser()
                else:
                    if self._fenetre is None:
                        return {
                            "ok": False,
                            "annule": False,
                            "message": "La fenêtre n'est pas prête.",
                        }
                    dossier = Path.home() / "Documents"
                    if not dossier.is_dir():
                        dossier = Path.home()
                    try:
                        choix = self._fenetre.create_file_dialog(
                            webview.FileDialog.SAVE,
                            directory=str(dossier),
                            save_filename=f"factures_{date.today().isoformat()}.xlsx",
                            file_types=("Classeur Excel (*.xlsx)",),
                        )
                    except Exception:
                        logger.exception("Selecteur d'export indisponible")
                        return {
                            "ok": False,
                            "annule": False,
                            "message": "Le sélecteur de fichier n'a pas pu s'ouvrir.",
                        }
                    if not choix:
                        return {"ok": False, "annule": True, "message": ""}
                    destination = Path(str(choix[0]))
                if destination.suffix.lower() != ".xlsx":
                    destination = destination.with_name(f"{destination.name}.xlsx")
                if not destination.parent.is_dir() or destination.is_dir():
                    return {
                        "ok": False,
                        "annule": False,
                        "message": "Le dossier choisi n'existe pas ou n'est pas accessible.",
                    }
                factures_selection = [facture for facture, _ in selection]
                pdf_presents = {facture.id: a_pdf for facture, a_pdf in selection}
                try:
                    excel_manager.ecrire_selection_factures(
                        factures_selection, pdf_presents, destination
                    )
                except Exception:
                    logger.exception(
                        "Export de la selection impossible vers %s", destination
                    )
                    return {
                        "ok": False,
                        "annule": False,
                        "message": (
                            "L'export n'a pas pu être enregistré. "
                            "Vérifiez le dossier choisi, puis réessayez."
                        ),
                    }
                nombre = len(factures_selection)
                message = (
                    f"Export enregistré : {nombre} facture"
                    f"{'s' if nombre > 1 else ''} exportée"
                    f"{'s' if nombre > 1 else ''} dans « {destination} »."
                )
                logger.info(
                    "Selection de %d facture(s) exportee : %s", nombre, destination
                )
                return {
                    "ok": True,
                    "annule": False,
                    "message": message,
                    "chemin": str(destination),
                    "nombre": nombre,
                }
        except (VerrouOccupe, securite_chemins.CheminDangereux) as exc:
            return {"ok": False, "annule": False, "message": str(exc)}

    def ouvrir_facture(self, identifiant: int) -> dict[str, Any]:
        """Ouvre le PDF d'une facture enregistree."""
        for facture in self._factures_enregistrees():
            if int(facture.id) != int(identifiant):
                continue
            chemin = self._chemin_facture(facture.fichier_archive)
            if chemin is None:
                return {
                    "ok": False,
                    "message": (
                        "Le PDF de cette facture n'est plus à l'endroit prévu. "
                        "Ouvrez le dossier de rangement pour le retrouver."
                    ),
                }
            return {"ok": self._ouvrir(chemin), "message": ""}
        return {"ok": False, "message": "Cette facture n'est plus dans la liste."}

    def ouvrir_paire(self, identifiant: int, autre_identifiant: int) -> dict[str, Any]:
        """Ouvre les deux PDF d'une paire de factures qui se ressemblent."""
        factures = {facture.id: facture for facture in self._factures_enregistrees()}
        ouverts = 0
        manquants: list[str] = []
        for cle in (identifiant, autre_identifiant):
            facture = factures.get(int(cle))
            if facture is None:
                continue
            chemin = self._chemin_facture(facture.fichier_archive)
            if chemin is None:
                manquants.append(facture.numero_facture or "sans numéro")
                continue
            if self._ouvrir(chemin):
                ouverts += 1
        if ouverts == 0:
            return {
                "ok": False,
                "message": (
                    "Aucun des deux PDF n'a pu être ouvert. Utilisez « Voir ces factures » "
                    "puis « Ouvrir le PDF »."
                ),
            }
        if manquants:
            return {
                "ok": True,
                "message": (
                    "Un PDF s'ouvre. L'autre est introuvable (n° "
                    f"{', '.join(manquants)})."
                ),
            }
        return {"ok": True, "message": "Les deux PDF s'ouvrent."}

    def corriger_facture(
        self,
        identifiant: int,
        fournisseur: str,
        numero: str,
        date_facture: str,
        montant_ttc: str,
        type_document: str = "FACTURE",
        taux_tva: str = "",
        date_echeance: str | None = None,
        date_paiement: str | None = None,
    ) -> dict[str, Any]:
        """Corrige une facture deja enregistree, puis met les tableaux a jour.

        `taux_tva` est facultatif : quand il est fourni, les lignes dont le
        taux n'a pas de compte comptable sont recalculees avec ce taux, sans
        changer le TTC ; les lignes valides restent intactes. `date_echeance`
        et `date_paiement` sont facultatifs : omis, ils gardent leur valeur.
        """
        try:
            chemins = self._chemins_surs()
            with Verrou("operations"):
                ok, message = corrections.modifier(
                    chemins,
                    int(identifiant),
                    fournisseur,
                    numero,
                    date_facture,
                    montant_ttc,
                    type_document,
                    taux_tva,
                    date_echeance,
                    date_paiement,
                )
        except (VerrouOccupe, securite_chemins.CheminDangereux) as exc:
            return {"ok": False, "message": str(exc), "etat": None}
        if ok:
            self._exporter_numbers_sans_bruit()
        return {"ok": ok, "message": message, "etat": self._etat() if ok else None}

    def modifier_paiement_facture(
        self,
        identifiant: int,
        date_echeance: str = "",
        date_paiement: str = "",
    ) -> dict[str, Any]:
        """Marque une facture payee ou a payer, avec sa date d'echeance."""
        try:
            chemins = self._chemins_surs()
            with Verrou("operations"):
                ok, message = corrections.modifier_paiement(
                    chemins, int(identifiant), date_echeance, date_paiement
                )
        except (VerrouOccupe, securite_chemins.CheminDangereux) as exc:
            return {"ok": False, "message": str(exc), "etat": None}
        return {"ok": ok, "message": message, "etat": self._etat() if ok else None}

    def annuler_facture(self, identifiant: int) -> dict[str, Any]:
        """Retire une facture des tableaux ; son PDF part dans factures_annulees."""
        try:
            chemins = self._chemins_surs()
            with Verrou("operations"):
                ok, message = corrections.annuler(chemins, int(identifiant))
        except (VerrouOccupe, securite_chemins.CheminDangereux) as exc:
            return {"ok": False, "message": str(exc), "etat": None}
        if ok:
            self._exporter_numbers_sans_bruit()
        return {"ok": ok, "message": message, "etat": self._etat() if ok else None}

    # -- validation humaine avant comptabilisation --------------------------
    def lister_factures_a_valider(self) -> dict[str, Any]:
        """Factures en attente, avec leurs motifs et l'etat de leur PDF."""
        try:
            chemins = self._chemins_surs()
            base = BaseFactures(chemins.base_db)
            factures = base.factures_a_valider()
        except Exception:
            logger.debug("Liste des factures a valider impossible", exc_info=True)
            return {
                "total": 0,
                "factures": [],
                "message": "La liste des factures à valider n'a pas pu être lue.",
            }
        resultats: list[dict[str, Any]] = []
        for facture in factures:
            avoir = facture.est_avoir
            resultats.append(
                {
                    "id": facture.id,
                    "date": facture.date_facture,
                    "fournisseur": facture.fournisseur_brut or facture.fournisseur or "Fournisseur",
                    "numero": facture.numero_facture,
                    "montant": round(facture.montant_ttc, 2),
                    "avoir": avoir,
                    "type": "AVOIR" if avoir else "FACTURE",
                    "numero_origine": facture.numero_facture_origine,
                    "destinataire": facture.destinataire,
                    "siren": facture.siren,
                    "numero_tva": facture.numero_tva,
                    "iban": facture.iban,
                    "motifs": list(facture.motifs),
                    "a_pdf": validation.chemin_pdf(chemins, facture) is not None,
                    "taux_sans_compte": tva.taux_sans_compte(facture.ventilation),
                }
            )
        return {"total": len(resultats), "factures": resultats}

    def valider_facture(self, identifiant: int) -> dict[str, Any]:
        """Valide une facture en attente et la comptabilise."""
        try:
            chemins = self._chemins_surs()
            with Verrou("operations"):
                ok, message = validation.valider(chemins, int(identifiant))
        except (VerrouOccupe, securite_chemins.CheminDangereux) as exc:
            return {"ok": False, "message": str(exc), "etat": None}
        if ok:
            self._exporter_numbers_sans_bruit()
        return {"ok": ok, "message": message, "etat": self._etat() if ok else None}

    def corriger_facture_a_valider(
        self,
        identifiant: int,
        fournisseur: str,
        numero: str,
        date_facture: str,
        montant_ttc: str,
        type_document: str = "FACTURE",
        taux_tva: str = "",
        numero_origine: str = "",
        destinataire: str | None = None,
        siren: str | None = None,
        numero_tva: str | None = None,
        iban: str | None = None,
    ) -> dict[str, Any]:
        """Corrige une facture en attente, puis la valide."""
        try:
            chemins = self._chemins_surs()
            with Verrou("operations"):
                ok, message = validation.corriger_et_valider(
                    chemins,
                    int(identifiant),
                    fournisseur,
                    numero,
                    date_facture,
                    montant_ttc,
                    type_document,
                    taux_tva,
                    numero_origine,
                    destinataire,
                    siren,
                    numero_tva,
                    iban,
                )
        except (VerrouOccupe, securite_chemins.CheminDangereux) as exc:
            return {"ok": False, "message": str(exc), "etat": None}
        if ok:
            self._exporter_numbers_sans_bruit()
        return {"ok": ok, "message": message, "etat": self._etat() if ok else None}

    def refuser_facture(self, identifiant: int) -> dict[str, Any]:
        """Refuse une facture en attente ; son PDF part dans documents_ecartes."""
        try:
            chemins = self._chemins_surs()
            with Verrou("operations"):
                ok, message = validation.refuser(chemins, int(identifiant))
        except (VerrouOccupe, securite_chemins.CheminDangereux) as exc:
            return {"ok": False, "message": str(exc), "etat": None}
        return {"ok": ok, "message": message, "etat": self._etat() if ok else None}

    def ouvrir_facture_a_valider(self, identifiant: int) -> dict[str, Any]:
        """Ouvre le PDF d'une facture en attente de validation."""
        try:
            chemins = self._chemins_surs()
            facture = BaseFactures(chemins.base_db).facture_a_valider(int(identifiant))
        except Exception:
            logger.debug("Ouverture d'une facture a valider impossible", exc_info=True)
            return {"ok": False, "message": "Cette facture n'est plus dans la liste."}
        if facture is None:
            return {"ok": False, "message": "Cette facture n'est plus dans la liste."}
        pdf = validation.chemin_pdf(chemins, facture)
        if pdf is None:
            return {
                "ok": False,
                "message": (
                    "Le PDF de cette facture n'est plus dans le dossier « À vérifier »."
                ),
            }
        return {"ok": self._ouvrir(pdf), "message": ""}

    def marquer_relance_verifiee(self, fournisseur_normalise: str, derniere: str) -> dict[str, Any]:
        """L'utilisateur a verifie : ce fournisseur sort de la liste jusqu'a sa prochaine facture."""
        relances.ecarter(fournisseur_normalise, derniere)
        return {"ok": True, "etat": self._etat()}

    def marquer_paire_verifiee(self, cle: str) -> dict[str, Any]:
        """L'utilisateur a regarde deux factures qui se ressemblaient : on ne les remontre plus."""
        doublons.ecarter(cle)
        return {"ok": True, "etat": self._etat()}

    def _exporter_numbers_sans_bruit(self) -> None:
        """Met aussi les copies Numbers a jour, sans jamais bloquer l'interface."""
        resultat = self.exporter_numbers()
        if not resultat.get("ok"):
            self._pousser("triErreur", {"message": str(resultat.get("message", ""))})

    # -- sauvegardes ---------------------------------------------------------
    def enregistrer_copie_cle(self) -> dict[str, Any]:
        """Enregistre une copie de la cle de dechiffrement dans un autre dossier."""
        if self._fenetre is None:
            return {"ok": False, "message": "La fenêtre n'est pas prête."}
        try:
            choix = self._fenetre.create_file_dialog(
                webview.FileDialog.FOLDER,
                directory=str(Path.home()),
            )
        except Exception:
            logger.exception("Selecteur de dossier pour la cle indisponible")
            return {
                "ok": False,
                "message": "Le sélecteur de dossier n'a pas pu s'ouvrir.",
            }
        if not choix:
            return {"ok": False, "annule": True, "message": ""}
        try:
            cible = sauvegarde.exporter_cle(choix[0], self.reglages.chemins())
        except (OSError, ValueError, RuntimeError) as exc:
            logger.warning("Copie de la cle refusee : %s", exc)
            return {"ok": False, "message": str(exc)}
        return {
            "ok": True,
            "chemin": str(cible),
            "message": (
                f"Copie de la clé enregistrée : {cible}. Gardez ce fichier "
                "secret et séparé des sauvegardes."
            ),
        }

    def sauvegarder_maintenant(self) -> dict[str, Any]:
        """Cree une copie de securite sans attendre la sauvegarde hebdomadaire."""
        source_copie: Path | None = None
        echec_preparation = ""
        try:
            chemins = self._chemins_surs()
            with Verrou("operations"):
                dossier, copies = sauvegarde.creer(chemins)
                if dossier is not None:
                    permissions.proteger_arbre(dossier)
                    source_copie, echec_preparation = sauvegarde.preparer_copie(
                        dossier, chemins
                    )
        except (VerrouOccupe, OSError, ValueError) as exc:
            logger.warning("Sauvegarde manuelle refusee : %s", exc)
            return {
                "ok": False,
                "message": str(exc),
                "etat": self._etat(),
            }
        copie_planifiee = False
        if source_copie is not None and dossier is not None:
            copie_planifiee = sauvegarde.demander_copie(
                source_copie, chemins, dossier.name
            )
        if dossier is None:
            message = sauvegarde.dernier_echec or (
                "La sauvegarde n'a pas pu être créée. Vérifiez l'espace libre du disque."
            )
        else:
            message = f"Sauvegarde créée : {copies} fichiers protégés."
            if echec_preparation:
                message += f" {echec_preparation}"
            elif copie_planifiee:
                message += " La copie vers le disque continue en arrière-plan."
        logger.info("Sauvegarde manuelle : %s", message)
        return {"ok": dossier is not None, "message": message, "etat": self._etat()}

    def sauvegarde_hebdomadaire(self, ouverture: bool = False) -> dict[str, Any]:
        """Cree la sauvegarde hebdomadaire si elle est due.

        Appelee a l'ouverture, par le minuteur qui tourne pendant que la fenetre
        reste ouverte, ou par un test. Le tri a son propre appel sous le verrou
        du pipeline.
        """
        try:
            chemins = self._chemins_surs()
        except (OSError, ValueError) as exc:
            logger.warning("Sauvegarde hebdomadaire refusee : %s", exc)
            return {
                "ok": False,
                "creee": False,
                "message": (
                    "La sauvegarde hebdomadaire n'a pas pu être créée. "
                    "Vérifiez les dossiers de l'application."
                ),
            }
        # Une installation neuve n'a pas encore de base : il n'y a rien a copier.
        if not Path(chemins.base_db).is_file():
            return {"ok": True, "creee": False, "message": ""}
        source_copie: Path | None = None
        echec_preparation = ""
        try:
            with Verrou("operations", chemins.verrou):
                dossier = sauvegarde.si_besoin(chemins, chemins.sauvegardes)
                if dossier is not None:
                    source_copie, echec_preparation = sauvegarde.preparer_copie(
                        dossier, chemins
                    )
        except VerrouOccupe as exc:
            logger.warning("Sauvegarde hebdomadaire impossible : %s", exc)
            if ouverture:
                message = (
                    "La sauvegarde hebdomadaire n'a pas pu être créée : "
                    "un autre traitement est en cours. Relancez l'application "
                    "quand il sera terminé."
                )
            else:
                message = (
                    "La sauvegarde hebdomadaire n'a pas pu être créée : "
                    "un autre traitement est en cours. Elle sera retentée "
                    "automatiquement."
                )
            return {"ok": False, "creee": False, "message": message}
        except Exception:  # une sauvegarde ne doit jamais empecher l'ouverture
            logger.exception("Sauvegarde hebdomadaire impossible")
            return {
                "ok": False,
                "creee": False,
                "message": (
                    "La sauvegarde hebdomadaire n'a pas pu être créée. "
                    "Vérifiez l'espace libre du disque."
                ),
            }
        copie_planifiee = False
        if source_copie is not None and dossier is not None:
            copie_planifiee = sauvegarde.demander_copie(
                source_copie, chemins, dossier.name
            )
        if dossier is not None:
            message = "Sauvegarde hebdomadaire créée."
            if echec_preparation:
                message += f" {echec_preparation}"
            elif copie_planifiee:
                message += " La copie vers le disque continue en arrière-plan."
            logger.info("Sauvegarde hebdomadaire creee : %s", dossier.name)
            return {
                "ok": True,
                "creee": True,
                "dossier": str(dossier),
                "message": message,
                "copie": echec_preparation,
            }
        if sauvegarde.dernier_echec:
            logger.warning("Sauvegarde hebdomadaire non creee : %s", sauvegarde.dernier_echec)
            return {"ok": False, "creee": False, "message": sauvegarde.dernier_echec}
        return {"ok": True, "creee": False, "message": ""}

    def sauvegarde_a_l_ouverture(self) -> dict[str, Any]:
        """Cree la sauvegarde hebdomadaire si elle est due, a l'ouverture."""
        return self.sauvegarde_hebdomadaire(ouverture=True)

    def verifier_archives_periodique(self) -> dict[str, Any]:
        """Verifie le dossier d'archives si le controle hebdomadaire est du.

        Appelee a l'ouverture et par le minuteur, en plus du controle fait
        apres chaque tri. Ne bloque jamais l'interface.

        Returns:
            ``ok``, ``execute`` (un controle a eu lieu) et ``avertissements``
            (anomalies du controle, meme deja connues).
        """
        try:
            chemins = self._chemins_surs()
        except (OSError, ValueError):
            logger.warning("Contrôle des archives refuse : chemins invalides")
            return {"ok": False, "execute": False, "avertissements": []}
        if not Path(chemins.base_db).is_file():
            return {"ok": True, "execute": False, "avertissements": []}
        try:
            with Verrou("operations", chemins.verrou):
                base = BaseFactures(chemins.base_db)
                rapport = verification_pdf.controler_periodiquement(base, chemins)
        except VerrouOccupe:
            return {"ok": False, "execute": False, "avertissements": []}
        except Exception:
            logger.exception("Contrôle périodique des archives impossible")
            return {
                "ok": False,
                "execute": False,
                "avertissements": [
                    "Le contrôle des PDF archivés n'a pas pu être terminé."
                ],
            }
        if rapport is None:
            anomalies = verification_pdf.anomalies_enregistrees(chemins)
            return {
                "ok": not anomalies,
                "execute": False,
                "avertissements": anomalies,
            }
        return {
            "ok": bool(rapport["ok"]),
            "execute": True,
            "avertissements": [str(a) for a in rapport["anomalies"]],
        }

    # -- restauration controlee ---------------------------------------------
    def lister_sauvegardes(self) -> dict[str, Any]:
        """Sauvegardes datees proposees dans la fenetre de restauration."""
        try:
            return {
                "ok": True,
                "sauvegardes": sauvegarde.lister(SAUVEGARDES_DIR),
            }
        except OSError as exc:
            logger.warning("Liste des sauvegardes illisible : %s", exc)
            return {
                "ok": False,
                "sauvegardes": [],
                "message": "Le dossier des sauvegardes n'a pas pu être lu.",
            }

    def choisir_sauvegarde(self) -> dict[str, Any]:
        """Laisse choisir un dossier de sauvegarde hors du dossier habituel."""
        if self._fenetre is None:
            return {"ok": False, "message": "Le sélecteur de dossier est indisponible."}
        depart = SAUVEGARDES_DIR if SAUVEGARDES_DIR.is_dir() else RACINE
        try:
            choix = self._fenetre.create_file_dialog(
                webview.FileDialog.FOLDER,
                directory=str(depart),
            )
        except Exception:
            logger.exception("Selecteur de sauvegarde indisponible")
            return {"ok": False, "message": "Le sélecteur de dossier est indisponible."}
        if not choix:
            return {"ok": False, "annule": True, "message": ""}
        return {"ok": True, "chemin": str(Path(choix[0]).expanduser().resolve())}

    @staticmethod
    def _refus_restauration(message: str) -> dict[str, Any]:
        """Refus lisible, sans detail technique, avec la meme forme que le succes."""
        return {
            "ok": False,
            "message": message,
            "manifeste_verifie": False,
            "cle_verifiee": False,
        }

    def verifier_restauration(self, dossier: str) -> dict[str, Any]:
        """Verifie le manifeste, les empreintes et la cle avant toute copie."""
        try:
            chemin = Path(str(dossier or "")).expanduser().resolve()
        except (OSError, ValueError):
            return self._refus_restauration("Ce dossier de sauvegarde est invalide.")
        if not chemin.is_dir():
            return self._refus_restauration("Ce dossier de sauvegarde est introuvable.")

        manifeste_fichier = chemin / "MANIFESTE.json"
        try:
            texte_manifeste = manifeste_fichier.read_text(encoding="utf-8")
        except FileNotFoundError:
            logger.warning("Sauvegarde sans manifeste : %s", chemin)
            return self._refus_restauration(
                "Le manifeste de cette sauvegarde est introuvable. "
                "Cette sauvegarde est incomplète ou trop ancienne : "
                "elle ne peut pas être restaurée."
            )
        except OSError as exc:
            logger.warning("Manifeste illisible : %s", exc)
            return self._refus_restauration(
                "Le manifeste de cette sauvegarde n'a pas pu être lu. "
                "Cette sauvegarde ne peut pas être restaurée."
            )
        try:
            manifeste = json.loads(texte_manifeste)
            fichiers = manifeste["fichiers"]
            if not isinstance(fichiers, list) or not fichiers:
                raise ValueError("Le manifeste ne contient aucun fichier.")
        except (ValueError, KeyError, TypeError) as exc:
            logger.warning("Manifeste incomplet : %s", exc)
            return self._refus_restauration(
                "Le manifeste de cette sauvegarde est illisible ou incomplet. "
                "Cette sauvegarde ne peut pas être restaurée."
            )

        # La verification des fichiers est separee de la lecture du manifeste :
        # une erreur de lecture d'un PDF ne doit pas dire que le manifeste est
        # illisible.
        try:
            valide, raison = sauvegarde.verifier_manifeste(chemin)
        except (OSError, ValueError, KeyError, TypeError) as exc:
            logger.warning("Vérification de sauvegarde impossible : %s", exc)
            return self._refus_restauration(
                "La vérification de cette sauvegarde a échoué. "
                "Elle ne peut pas être restaurée."
            )
        if not valide:
            logger.warning("Sauvegarde invalide : %s", raison)
            if "manifeste" in raison.lower():
                return self._refus_restauration(
                    "Le manifeste de cette sauvegarde est illisible ou incomplet. "
                    "Cette sauvegarde ne peut pas être restaurée."
                )
            return self._refus_restauration(f"Vérification impossible : {raison}")

        chiffree = isinstance(manifeste.get("chiffrement"), dict)
        texte_date = chemin.name
        try:
            texte_date = datetime.strptime(chemin.name, "%Y-%m-%d").strftime("%d/%m/%Y")
        except ValueError:
            pass
        if chiffree:
            resume = (
                f"Sauvegarde vérifiée : {len(fichiers)} fichier(s). "
                "Manifeste et empreintes valides. Clé de déchiffrement vérifiée."
            )
        else:
            resume = (
                f"Sauvegarde vérifiée : {len(fichiers)} fichier(s). "
                "Manifeste et empreintes valides. Ancienne copie non chiffrée."
            )
        return {
            "ok": True,
            "chemin": str(chemin),
            "date": texte_date,
            "fichiers": len(fichiers),
            "chiffree": chiffree,
            "manifeste_verifie": True,
            "cle_verifiee": chiffree,
            "message": resume,
        }

    def restaurer_sauvegarde(self, dossier: str, confirmation: str) -> dict[str, Any]:
        """Restaure dans un nouveau dossier temporaire, jamais dans l'application."""
        if confirmation != "RESTAURER":
            return self._refus_restauration(
                "La restauration exige la confirmation RESTAURER."
            )
        verification = self.verifier_restauration(dossier)
        if not verification.get("ok"):
            return verification
        destination = Path(tempfile.mkdtemp(prefix="facture-auto-reprise-"))
        try:
            resultat = sauvegarde.restaurer(str(verification["chemin"]), destination)
        except (OSError, ValueError, RuntimeError) as exc:
            shutil.rmtree(destination, ignore_errors=True)
            logger.warning("Restauration refusee : %s", exc)
            return {"ok": False, "message": f"La restauration a échoué : {exc}"}
        self._derniere_restauration = destination
        logger.info("Restauration temporaire terminee dans %s", destination)
        return {
            "ok": True,
            "message": (
                f"Restauration terminée : {resultat['fichiers']} fichier(s) "
                "restauré(s) dans un dossier temporaire. Les données actuelles "
                "n'ont pas été modifiées."
            ),
            "destination": str(destination),
            "fichiers": resultat["fichiers"],
            "base": resultat["base"],
            "verifie": True,
        }

    def ouvrir_restauration(self) -> bool:
        """Ouvre le dernier dossier de restauration cree par cette fenetre."""
        destination = getattr(self, "_derniere_restauration", None)
        if destination is None or not Path(destination).is_dir():
            return False
        return self._ouvrir(Path(destination))

    # -- glisser-deposer natif ---------------------------------------------
    def sur_depot(self, evenement: dict[str, Any]) -> dict[str, Any] | None:
        """Callback du glisser-deposer PyWebView (chemins complets des fichiers)."""
        fichiers = (evenement.get("dataTransfer") or {}).get("files") or []
        chemins = [
            fichier.get("pywebviewFullPath")
            for fichier in fichiers
            if fichier.get("pywebviewFullPath")
        ]
        if not chemins:
            self._pousser(
                "depotRefuse",
                {"message": "Déposez les fichiers dans le rectangle en pointillés, ou cliquez dedans pour les choisir."},
            )
            return None
        resultat = self._copier(chemins)
        etat = self._etat()
        etat.update(resultat)
        self._pousser("depotRecu", etat)
        return etat
