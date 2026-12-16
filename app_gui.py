#!/usr/bin/env python3
"""Interface graphique du tri des factures (PyWebView).

Le demarrage de la fenetre reste dans ce fichier. Les fonctions exposees a la
page sont dans ``src.api_gui``.
"""

from __future__ import annotations

import logging
import os
import threading
from collections.abc import Callable

import webview

from src import correction_avoir, permissions, securite_logs
from src.api_gui import Api
from src.config import LOG_DIR, RACINE, charger_env

logger = logging.getLogger("interface")

#: Une verification par heure suffit : la copie est due au bout de sept jours.
INTERVALLE_VERIFICATION_SAUVEGARDE = 3600.0


class SurveillanceSauvegarde:
    """Verifie la sauvegarde hebdomadaire pendant que la fenetre reste ouverte."""

    def __init__(
        self,
        action: Callable[[], object],
        intervalle: float = INTERVALLE_VERIFICATION_SAUVEGARDE,
    ) -> None:
        self._action = action
        self._intervalle = max(0.01, float(intervalle))
        self._arret = threading.Event()
        self._fil = threading.Thread(
            target=self._boucle,
            name="sauvegarde-hebdomadaire",
            daemon=True,
        )

    def demarrer(self) -> None:
        """Demarre la verification en arriere-plan."""
        self._fil.start()

    def arreter(self) -> None:
        """Demande l'arret et attend la fin du controle en cours."""
        self._arret.set()
        if self._fil.is_alive():
            self._fil.join(timeout=2.0)
        if self._fil.is_alive():
            logger.warning(
                "Arret de la surveillance : un controle est encore en cours."
            )

    def _boucle(self) -> None:
        # La premiere verification attend un intervalle : l'ouverture vient de
        # verifier la sauvegarde, inutile de refaire le controle tout de suite.
        while not self._arret.wait(self._intervalle):
            try:
                self._action()
            except Exception:
                logger.exception("Verification de la sauvegarde hebdomadaire impossible")


class RappelSauvegarde:
    """Met l'interface au courant du resultat du minuteur."""

    def __init__(self, api: Api) -> None:
        self._api = api
        self._dernier_echec = ""
        self._dernieres_anomalies: tuple[str, ...] = ()

    def __call__(self) -> None:
        resultat = self._api.sauvegarde_hebdomadaire()
        if resultat.get("creee"):
            texte = (
                str(resultat.get("message") or "").strip()
                or "Sauvegarde hebdomadaire créée."
            )
            self._api._pousser("sauvegardeCreee", {"texte": texte})
            self._dernier_echec = ""
        elif resultat.get("ok"):
            self._dernier_echec = ""
        else:
            message = str(resultat.get("message") or "").strip()
            # Un tri occupe le verrou : la copie sera retentee a la prochaine heure.
            if "autre traitement" not in message:
                message = message or "La sauvegarde hebdomadaire n'a pas pu être créée."
                if message != self._dernier_echec:
                    self._api._pousser("messageSauvegarde", {"texte": message})
                self._dernier_echec = message
        self._signaler_archives()

    def _signaler_archives(self) -> None:
        """Affiche les PDF non conformes trouves par le controle hebdomadaire."""
        try:
            resultat = self._api.verifier_archives_periodique()
        except Exception:
            logger.exception("Verification periodique des archives impossible")
            return
        avertissements = resultat.get("avertissements")
        anomalies = (
            tuple(str(a) for a in avertissements)
            if isinstance(avertissements, list)
            else ()
        )
        if anomalies and anomalies != self._dernieres_anomalies:
            self._api._pousser(
                "avertissementsArchives", {"avertissements": list(anomalies)}
            )
        self._dernieres_anomalies = anomalies


def configurer_journalisation() -> None:
    # Le journal est plafonne : une journee de tri peut ecrire beaucoup de
    # lignes, et rien ne doit finir par saturer le disque du poste.
    securite_logs.configurer_journalisation(
        LOG_DIR / "interface.log",
        console=False,
    )


def _attacher_glisser_deposer(api: Api, fenetre: webview.Window) -> None:
    """Branche le depot de fichiers sur la zone en pointilles."""
    try:
        zone = fenetre.dom.get_element("#zone-depot")
        if zone is None:
            logger.warning("Zone de depot introuvable dans la page.")
            return
        # PyWebView 6 expose les evenements DOM comme des objets auxquels on
        # s'abonne avec `+=` (l'ancien appel `zone.events.drop(...)` n'existe plus).
        zone.events.drop += api.sur_depot
        logger.info("Glisser-deposer actif.")
    except Exception:
        logger.exception("Glisser-deposer indisponible")


def _taille_fenetre() -> tuple[int, int, int, int]:
    """Taille de la fenetre qui tient sur l'ecran (portables de magasin en 1366x768).

    La zone de travail (ecran sans la barre des taches) est mesuree dans le meme
    repere que la fenetre : le resultat tient donc aussi sur un ecran agrandi a
    125 % ou 150 %, ou une fenetre trop large serait rognee.

    Returns:
        (largeur, hauteur, largeur minimale, hauteur minimale)
    """
    largeur, hauteur = 1200, 960
    if os.name == "nt":
        try:
            import ctypes
            from ctypes import wintypes

            user32 = ctypes.windll.user32  # type: ignore[attr-defined]
            zone = wintypes.RECT()
            # SPI_GETWORKAREA : ecran moins la barre des taches.
            ok = user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(zone), 0)
            if ok and zone.right > zone.left and zone.bottom > zone.top:
                largeur = min(largeur, int((zone.right - zone.left) * 0.96))
                hauteur = min(hauteur, int((zone.bottom - zone.top) * 0.94))
            else:
                ecran_largeur = int(user32.GetSystemMetrics(0) or 0)
                ecran_hauteur = int(user32.GetSystemMetrics(1) or 0)
                if ecran_largeur > 0 and ecran_hauteur > 0:
                    largeur = min(largeur, int(ecran_largeur * 0.94))
                    hauteur = min(hauteur, int(ecran_hauteur * 0.92))
        except Exception:  # pragma: no cover - defensive
            logger.debug("Taille de l'ecran illisible", exc_info=True)
    largeur = max(largeur, 640)
    hauteur = max(hauteur, 560)
    return largeur, hauteur, min(1000, largeur), min(780, hauteur)


def _signaler_erreur_windows(message: str) -> None:
    """Affiche une boite de dialogue Windows.

    Lancee par pythonw.exe, l'application n'a aucune console : sans ce message,
    un demarrage impossible se traduirait par un double-clic sans aucun effet.
    """
    if os.name != "nt":
        logger.error("%s", message)
        return
    try:
        import ctypes

        ctypes.windll.user32.MessageBoxW(  # type: ignore[attr-defined]
            None, message, "Tri Automatique des Factures", 0x10
        )
    except Exception:  # pragma: no cover - defensive
        logger.debug("Boite de dialogue Windows indisponible", exc_info=True)


def demarrer() -> None:
    charger_env()
    configurer_journalisation()

    api = Api()
    try:
        reprises = correction_avoir.reprendre(api.reglages.chemins())
        if reprises:
            logger.warning("Reprises de correction au demarrage : %s", " | ".join(reprises))
    except Exception as exc:
        logger.exception("Reprise des corrections impossible")
        _signaler_erreur_windows(
            "Une correction interrompue n'a pas pu être restaurée.\n\n"
            "Fermez l'application, vérifiez le journal indiqué dans le log, "
            "puis relancez.\n\n"
            f"Détail technique : {exc}"
        )
        raise SystemExit(1) from exc
    try:
        permissions.proteger_fichiers(api.reglages.chemins())
    except Exception:
        logger.debug("Protection des fichiers au demarrage impossible", exc_info=True)
    try:
        sauvegarde_ouverture = api.sauvegarde_a_l_ouverture()
    except Exception:  # une sauvegarde ne doit jamais bloquer l'ouverture
        logger.exception("Sauvegarde a l'ouverture impossible")
        sauvegarde_ouverture = {"ok": False, "creee": False, "message": ""}
    try:
        archives_ouverture = api.verifier_archives_periodique()
    except Exception:  # un controle ne doit jamais bloquer l'ouverture
        logger.exception("Verification des archives a l'ouverture impossible")
        archives_ouverture = {"ok": True, "execute": False, "avertissements": []}
    etat = api.etat_initial()
    logger.info(
        "Demarrage de l'interface | arrivee=%s | rangement=%s",
        etat["reglages"]["dossier_entree"],
        etat["reglages"]["dossier_archives"],
    )

    largeur, hauteur, largeur_mini, hauteur_mini = _taille_fenetre()
    fenetre = webview.create_window(
        "Tri Automatique des Factures",
        str(RACINE / "ui" / "index.html"),
        js_api=api,
        width=largeur,
        height=hauteur,
        min_size=(largeur_mini, hauteur_mini),
        background_color="#F5F6F8",
    )
    assert fenetre is not None
    api.attacher(fenetre)

    def _sur_chargement() -> None:
        logger.info("Interface chargee.")
        if not sauvegarde_ouverture.get("ok"):
            texte = str(sauvegarde_ouverture.get("message") or "").strip()
            api._pousser(
                "messageSauvegarde",
                {
                    "texte": texte
                    or "La sauvegarde hebdomadaire n'a pas pu être créée."
                },
            )
        elif sauvegarde_ouverture.get("creee") and sauvegarde_ouverture.get("copie"):
            api._pousser(
                "messageSauvegarde",
                {"texte": str(sauvegarde_ouverture.get("copie"))},
            )
        avertissements_archives = archives_ouverture.get("avertissements")
        if isinstance(avertissements_archives, list) and avertissements_archives:
            api._pousser(
                "avertissementsArchives",
                {
                    "avertissements": [
                        str(avertissement) for avertissement in avertissements_archives
                    ]
                },
            )
        _attacher_glisser_deposer(api, fenetre)

    fenetre.events.loaded += _sur_chargement
    # Une copie externe en attente doit finir avant que la fenetre ne ferme.
    fenetre.events.closing += api.fermer
    surveillance: SurveillanceSauvegarde | None = None
    try:
        surveillance = SurveillanceSauvegarde(RappelSauvegarde(api))
        surveillance.demarrer()
    except Exception:  # le minuteur ne doit jamais bloquer l'ouverture
        logger.exception("Surveillance de la sauvegarde non demarree")
    try:
        webview.start(debug=False)
    except Exception as exc:
        logger.exception("Ouverture de la fenetre impossible")
        _signaler_erreur_windows(
            "La fenêtre n'a pas pu s'ouvrir.\n\n"
            "Sur Windows 11, le composant gratuit « Microsoft Edge WebView2 » "
            "est peut-être manquant : installez-le depuis le site de Microsoft, "
            "puis relancez le logiciel.\n\n"
            f"Détail technique : {exc}\n"
            f"Journal : {LOG_DIR / 'interface.log'}"
        )
        raise SystemExit(1) from exc
    finally:
        if surveillance is not None:
            surveillance.arreter()


if __name__ == "__main__":
    demarrer()
