"""Tests du demarrage de la fenetre, sans ouvrir PyWebView."""

from __future__ import annotations

import threading
import time
from types import SimpleNamespace
from typing import cast

import pytest

import app_gui


class Evenement:
    def __init__(self) -> None:
        self.abonnes: list[object] = []

    def __iadd__(self, fonction: object) -> "Evenement":
        self.abonnes.append(fonction)
        return self


class FenetreFactice:
    def __init__(self) -> None:
        self.events = SimpleNamespace(loaded=Evenement(), closing=Evenement())
        self.surveillance: object | None = None


class SurveillanceFactice:
    def __init__(self, action: object) -> None:
        self.action = action
        self.demarree = False
        self.arretee = False

    def demarrer(self) -> None:
        self.demarree = True

    def arreter(self) -> None:
        self.arretee = True


class ApiFactice:
    def __init__(
        self, resultat: dict | Exception, archives: dict | None = None
    ) -> None:
        self.resultat = resultat
        self.archives = archives or {
            "ok": True,
            "execute": False,
            "avertissements": [],
        }
        self.reglages = SimpleNamespace(chemins=lambda: None)
        self.appels: list[str] = []
        self.messages: list[dict] = []

    def verifier_archives_periodique(self) -> dict:
        self.appels.append("archives")
        return self.archives

    def sauvegarde_a_l_ouverture(self) -> dict:
        self.appels.append("sauvegarde")
        if isinstance(self.resultat, Exception):
            raise self.resultat
        return self.resultat

    def sauvegarde_hebdomadaire(self) -> dict:
        self.appels.append("sauvegarde_hebdomadaire")
        return {"ok": True, "creee": False, "message": ""}

    def etat_initial(self) -> dict:
        self.appels.append("etat")
        return {
            "reglages": {"dossier_entree": "entree", "dossier_archives": "archives"}
        }

    def attacher(self, _fenetre: object) -> None:
        self.appels.append("attacher")

    def fermer(self) -> None:
        self.appels.append("fermer")

    def _pousser(self, fonction: str, charge: dict) -> None:
        self.appels.append(f"pousser:{fonction}")
        self.messages.append(charge)


class ApiRappelFactice:
    def __init__(
        self, resultats: list[dict], archives_resultats: list[dict] | None = None
    ) -> None:
        self.resultats = resultats
        self.archives_resultats = archives_resultats or []
        self.poussees: list[tuple[str, dict]] = []

    def sauvegarde_hebdomadaire(self) -> dict:
        return self.resultats.pop(0)

    def verifier_archives_periodique(self) -> dict:
        if self.archives_resultats:
            return self.archives_resultats.pop(0)
        return {"ok": True, "execute": False, "avertissements": []}

    def _pousser(self, fonction: str, charge: dict) -> None:
        self.poussees.append((fonction, charge))


def _preparer(
    monkeypatch: pytest.MonkeyPatch, api: ApiFactice, fenetre: FenetreFactice
) -> list[FenetreFactice]:
    creations: list[FenetreFactice] = []

    def creer_fenetre(*_args: object, **_kwargs: object) -> FenetreFactice:
        creations.append(fenetre)
        return fenetre

    monkeypatch.setattr(app_gui, "charger_env", lambda: None)
    monkeypatch.setattr(app_gui, "configurer_journalisation", lambda: None)
    monkeypatch.setattr(app_gui, "Api", lambda: api)
    monkeypatch.setattr(
        app_gui, "correction_avoir", SimpleNamespace(reprendre=lambda _chemins: [])
    )
    monkeypatch.setattr(
        app_gui, "permissions", SimpleNamespace(proteger_fichiers=lambda _chemins: None)
    )
    monkeypatch.setattr(app_gui, "_taille_fenetre", lambda: (1200, 960, 1000, 780))
    monkeypatch.setattr(app_gui, "_attacher_glisser_deposer", lambda _api, _fenetre: None)
    monkeypatch.setattr(app_gui.webview, "create_window", creer_fenetre)
    monkeypatch.setattr(app_gui.webview, "start", lambda **_kwargs: None)

    def creer_surveillance(action: object) -> SurveillanceFactice:
        surveillance = SurveillanceFactice(action)
        fenetre.surveillance = surveillance
        return surveillance

    monkeypatch.setattr(app_gui, "SurveillanceSauvegarde", creer_surveillance)
    return creations


def _charger(fenetre: FenetreFactice) -> None:
    """Declenche l'evenement « page chargee », comme le fait PyWebView."""
    for fonction in fenetre.events.loaded.abonnes:
        assert callable(fonction)
        fonction()


def test_le_demarrage_cree_la_sauvegarde_avant_l_etat(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    api = ApiFactice({"ok": True, "creee": True, "dossier": "/tmp/sauvegarde", "message": ""})
    fenetre = FenetreFactice()
    creations = _preparer(monkeypatch, api, fenetre)

    app_gui.demarrer()
    _charger(fenetre)

    assert api.appels == ["sauvegarde", "archives", "etat", "attacher"]
    assert creations == [fenetre]
    assert api.messages == []
    assert isinstance(fenetre.surveillance, SurveillanceFactice)
    assert fenetre.surveillance.demarree is True
    assert fenetre.surveillance.arretee is True
    assert isinstance(fenetre.surveillance.action, app_gui.RappelSauvegarde)


def test_le_demarrage_affiche_les_anomalies_des_archives(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    anomalie = "PDF non conforme pour la facture F-1 : PDF tronqué."
    api = ApiFactice(
        {"ok": True, "creee": False, "message": ""},
        {"ok": False, "execute": True, "avertissements": [anomalie]},
    )
    fenetre = FenetreFactice()
    _preparer(monkeypatch, api, fenetre)

    app_gui.demarrer()
    _charger(fenetre)

    assert api.messages == [{"avertissements": [anomalie]}]
    assert "pousser:avertissementsArchives" in api.appels


def test_la_fermeture_attend_la_copie_externe(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    api = ApiFactice({"ok": True, "creee": False, "message": ""})
    fenetre = FenetreFactice()
    _preparer(monkeypatch, api, fenetre)

    app_gui.demarrer()
    for fonction in fenetre.events.closing.abonnes:
        assert callable(fonction)
        fonction()

    assert "fermer" in api.appels


def test_le_demarrage_affiche_l_echec_de_la_sauvegarde(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    texte = (
        "La sauvegarde hebdomadaire n'a pas pu être créée. "
        "Vérifiez l'espace libre du disque."
    )
    api = ApiFactice({"ok": False, "creee": False, "message": texte})
    fenetre = FenetreFactice()
    creations = _preparer(monkeypatch, api, fenetre)

    app_gui.demarrer()
    _charger(fenetre)

    assert api.messages == [{"texte": texte}]
    # Le nom doit rester celui de la fonction JavaScript de la page.
    assert "pousser:messageSauvegarde" in api.appels
    assert creations == [fenetre]


def test_le_demarrage_affiche_l_echec_de_la_copie(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    texte = "Le dossier de copie n'existe pas. Branchez le disque puis choisissez-le."
    api = ApiFactice(
        {
            "ok": True,
            "creee": True,
            "dossier": "/tmp/sauvegarde",
            "message": "Sauvegarde hebdomadaire créée.",
            "copie": texte,
        }
    )
    fenetre = FenetreFactice()
    _preparer(monkeypatch, api, fenetre)

    app_gui.demarrer()
    _charger(fenetre)

    assert api.messages == [{"texte": texte}]
    assert "pousser:messageSauvegarde" in api.appels


def test_le_demarrage_ouvre_la_fenetre_si_la_sauvegarde_echoue(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    api = ApiFactice(RuntimeError("chiffrement"))
    fenetre = FenetreFactice()
    creations = _preparer(monkeypatch, api, fenetre)

    app_gui.demarrer()
    _charger(fenetre)

    assert creations == [fenetre]
    assert api.messages == [
        {"texte": "La sauvegarde hebdomadaire n'a pas pu être créée."}
    ]


def test_la_surveillance_verifie_la_sauvegarde_sans_ouverture() -> None:
    instants: list[float] = []
    deuxieme = threading.Event()

    def action() -> None:
        instants.append(time.monotonic())
        if len(instants) >= 2:
            deuxieme.set()

    surveillance = app_gui.SurveillanceSauvegarde(action, intervalle=0.05)
    surveillance.demarrer()
    try:
        assert deuxieme.wait(2.0)
    finally:
        surveillance.arreter()
    assert len(instants) >= 2
    # Une boucle occupee appellerait presque sans attente.
    assert instants[1] - instants[0] >= 0.02


def test_la_surveillance_continue_apres_une_erreur() -> None:
    appels: list[int] = []
    deuxieme = threading.Event()

    def action() -> None:
        appels.append(1)
        if len(appels) == 1:
            raise RuntimeError("disque occupe")
        deuxieme.set()

    surveillance = app_gui.SurveillanceSauvegarde(action, intervalle=0.01)
    surveillance.demarrer()
    try:
        assert deuxieme.wait(2.0)
    finally:
        surveillance.arreter()
    assert len(appels) >= 2


def test_le_rappel_signale_la_copie_creee() -> None:
    api = ApiRappelFactice([{"ok": True, "creee": True, "message": ""}])
    app_gui.RappelSauvegarde(cast(app_gui.Api, api))()
    assert api.poussees == [
        ("sauvegardeCreee", {"texte": "Sauvegarde hebdomadaire créée."})
    ]


def test_le_rappel_transmet_le_message_de_copie() -> None:
    texte = (
        "Sauvegarde hebdomadaire créée. La copie externe n'a pas pu être créée : "
        "le disque est absent."
    )
    api = ApiRappelFactice([{"ok": True, "creee": True, "message": texte}])
    app_gui.RappelSauvegarde(cast(app_gui.Api, api))()
    assert api.poussees == [("sauvegardeCreee", {"texte": texte})]


def test_le_rappel_ne_repete_pas_le_meme_echec() -> None:
    panne = {"ok": False, "creee": False, "message": "Disque plein."}
    api = ApiRappelFactice(
        [
            panne,
            panne,
            {"ok": True, "creee": False, "message": ""},
            panne,
        ]
    )
    rappel = app_gui.RappelSauvegarde(cast(app_gui.Api, api))
    rappel()
    rappel()
    rappel()
    rappel()
    assert api.poussees == [
        ("messageSauvegarde", {"texte": "Disque plein."}),
        ("messageSauvegarde", {"texte": "Disque plein."}),
    ]


def test_le_rappel_signale_les_anomalies_des_archives() -> None:
    anomalie = "PDF non conforme pour la facture F-1 : PDF tronqué."
    api = ApiRappelFactice(
        [
            {"ok": True, "creee": False, "message": ""},
            {"ok": True, "creee": False, "message": ""},
        ],
        [
            {"ok": False, "execute": True, "avertissements": [anomalie]},
            {"ok": False, "execute": False, "avertissements": [anomalie]},
        ],
    )
    rappel = app_gui.RappelSauvegarde(cast(app_gui.Api, api))
    rappel()
    rappel()
    assert api.poussees == [
        ("avertissementsArchives", {"avertissements": [anomalie]})
    ]


def test_le_rappel_ignore_le_verrou_occupe() -> None:
    api = ApiRappelFactice(
        [
            {
                "ok": False,
                "creee": False,
                "message": (
                    "La sauvegarde hebdomadaire n'a pas pu être créée : "
                    "un autre traitement est en cours. Elle sera retentée "
                    "automatiquement."
                ),
            }
        ]
    )
    app_gui.RappelSauvegarde(cast(app_gui.Api, api))()
    assert api.poussees == []
