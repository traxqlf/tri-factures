"""Tests de l'API exposee a la page web, sans ouvrir de fenetre."""

from __future__ import annotations

import base64
import shutil
import sqlite3
import threading
import time
from dataclasses import replace
from datetime import date, datetime, timedelta
from pathlib import Path

import pytest
from openpyxl import load_workbook

import app_gui
from src import api_gui, chiffrement_sauvegarde, mails_ignores, sauvegarde
from src.config import Chemins
from src.database import BaseFactures, sha256_fichier
from src.extractor import FactureExtraite, LigneTVA
from src.settings import Reglages


class ReglagesIso(Reglages):
    """Reglages reels, mais chemins de travail confines dans le bac a sable."""

    def __init__(self, fichier: Path, base: Chemins) -> None:
        self.base = base
        super().__init__(fichier)
        for cle, valeur in {
            "dossier_entree": base.entree,
            "dossier_archives": base.archives,
            "fichier_suivi_excel": base.suivi_xlsx,
            "fichier_tva_excel": base.tva_xlsx,
            "dossier_comptable": base.comptable,
        }.items():
            self.definir(cle, str(valeur))

    def chemin_absolu(self, cle: str) -> Path:
        valeur = str(self.get(cle) or "")
        chemin = Path(valeur).expanduser()
        return chemin if chemin.is_absolute() else self.base.entree.parent / chemin

    def chemins(self) -> Chemins:
        return Chemins(
            entree=self.chemin_absolu("dossier_entree"),
            archives=self.chemin_absolu("dossier_archives"),
            suivi_xlsx=self.chemin_absolu("fichier_suivi_excel"),
            tva_xlsx=self.chemin_absolu("fichier_tva_excel"),
            base_db=self.base.base_db,
            a_verifier=self.base.a_verifier,
            doublons=self.base.doublons,
            ecartes=self.base.ecartes,
            comptable=self.chemin_absolu("dossier_comptable"),
            copie_sauvegardes=self.copie_sauvegardes(),
            sauvegardes=self.base.sauvegardes,
            verrou=self.base.verrou,
        )


class VerrouFactice:
    """Verrou de test qui retient s'il est encore tenu pendant la copie."""

    actif = False

    def __init__(self, *_args: object, **_kwargs: object) -> None:
        pass

    def __enter__(self) -> "VerrouFactice":
        VerrouFactice.actif = True
        return self

    def __exit__(self, *_args: object) -> None:
        VerrouFactice.actif = False


class FenetreFactice:
    def __init__(self, choix: list[str] | None = None) -> None:
        self.choix = choix or []
        self.scripts: list[str] = []

    def create_file_dialog(self, *_args: object, **_kwargs: object) -> list[str]:
        return self.choix

    def evaluate_js(self, script: str) -> None:
        self.scripts.append(script)


@pytest.fixture
def api(chemins: Chemins, tmp_path: Path) -> api_gui.Api:
    instance = api_gui.Api.__new__(api_gui.Api)
    instance.reglages = ReglagesIso(tmp_path / "settings.json", chemins)
    instance._fenetre = None
    instance._en_cours = False
    instance._verrou = threading.Lock()
    instance._outlook_en_cours = False
    instance._outlook_lien = ""
    return instance


def test_etat_vide_et_compteurs(api: api_gui.Api, chemins: Chemins) -> None:
    etat = api.etat_initial()
    assert etat["fichiers"] == 0
    assert etat["tableaux"]["nombre"] == 0
    assert etat["bilan"] == {"factures": 0, "doublons": 0, "a_verifier": 0}
    assert chemins.entree.is_dir()


def test_avertissements_factures_taux_sans_compte(
    api: api_gui.Api, chemins: Chemins, facture: FactureExtraite
) -> None:
    base = BaseFactures(chemins.base_db)
    base.enregistrer(facture, "a" * 64, "test", "f.pdf")
    invalide = FactureExtraite(
        type_document="facture",
        fournisseur_brut="HOTEL DU MIDI",
        numero_facture="H-2026-007",
        date_facture="2026-02-03",
        montant_ht=100.0,
        ventilation_tva=[LigneTVA(taux=8.5, base_ht=100.0, montant_tva=8.5)],
        montant_tva_total=8.5,
        montant_ttc=108.5,
        est_un_avoir=False,
    )
    identifiant = base.enregistrer(invalide, "b" * 64, "test", "h.pdf")
    avant = base.obtenir(identifiant)

    etat = api.etat_initial()
    alertes = etat["avertissements_factures"]
    assert len(alertes) == 1
    alerte = alertes[0]
    assert "HOTEL DU MIDI" in alerte
    assert "H-2026-007" in alerte
    assert "03/02/2026" in alerte
    assert "8,5 %" in alerte
    assert "sans compte comptable" in alerte
    assert "export comptable" in alerte
    assert "Mes factures" in alerte

    resultat = api.rechercher_dans_mes_factures("hotel")
    assert resultat["resultats"][0]["taux_sans_compte"] == [8.5]

    # Le controle est en lecture seule : rien n'est modifie automatiquement.
    assert base.compter() == 2
    assert base.obtenir(identifiant) == avant

    assert "annulez-la" in alerte

    base.supprimer(identifiant)
    assert api.rafraichir()["avertissements_factures"] == []


def test_avertissements_factures_lecture_impossible(
    api: api_gui.Api, monkeypatch: pytest.MonkeyPatch
) -> None:
    def panne(*_args: object, **_kwargs: object) -> None:
        raise RuntimeError("base illisible")

    monkeypatch.setattr(api_gui.BaseFactures, "toutes_les_factures", panne)
    alertes = api._avertissements_factures()
    assert len(alertes) == 1
    assert "n'a pas pu être fait" in alertes[0]


def test_resume_tableaux_et_bilan(
    api: api_gui.Api, chemins: Chemins, facture: FactureExtraite
) -> None:
    BaseFactures(chemins.base_db).enregistrer(facture, "a" * 64, "test", "f.pdf")
    resume = api.resume_tableaux()
    assert resume["nombre"] == 1
    assert resume["totaux"] == {"ht": 100.0, "tva": 20.0, "ttc": 120.0}
    assert resume["tva_mois"][0]["mois"] == "2026-01"
    assert api._bilan_actuel(resume)["factures"] == 1
    assert api._compter_pdf(chemins.doublons) == 0


def test_compter_et_copier_fichiers(api: api_gui.Api, chemins: Chemins, tmp_path: Path) -> None:
    (chemins.entree / "facture.pdf").write_bytes(b"pdf")
    (chemins.entree / "note.txt").write_text("x", encoding="utf-8")
    assert api.compter_fichiers() == 1
    source = tmp_path / "nouveau.pdf"
    source.write_bytes(b"pdf")
    resultat = api._copier([str(source), str(tmp_path / "ignore.txt")])
    assert resultat == {"ajoutes": 1, "ignores": 1}
    assert (chemins.entree / "nouveau.pdf").is_file()


def test_choisir_dossier_et_fichier(
    api: api_gui.Api, chemins: Chemins, tmp_path: Path
) -> None:
    nouveau = tmp_path / "nouveau_dossier"
    nouveau.mkdir()
    api._fenetre = FenetreFactice([str(nouveau)])
    etat = api.choisir_dossier("dossier_entree")
    assert etat["reglages"]["dossier_entree"] == str(nouveau)
    assert api.reglages.get("dossier_entree") == str(nouveau)

    fichier = tmp_path / "classeur.xlsx"
    fichier.write_text("x", encoding="utf-8")
    api._fenetre = FenetreFactice([str(fichier)])
    etat_fichier = api.choisir_fichier("fichier_suivi_excel")
    assert etat_fichier["reglages"]["fichier_suivi_excel"] == str(fichier)


def test_choisir_dossier_refuse_ne_change_rien(
    api: api_gui.Api, tmp_path: Path
) -> None:
    # Le dossier personnel est refuse sans rien y creer.
    dossier_projet = Path.home()
    api._fenetre = FenetreFactice([str(dossier_projet)])
    etat = api.choisir_dossier("dossier_entree")
    assert etat.get("message")
    assert api.reglages.get("dossier_entree") != str(dossier_projet)


def test_choisir_dossier_de_copie(api: api_gui.Api, tmp_path: Path) -> None:
    copie = tmp_path / "copie"
    copie.mkdir()
    api._fenetre = FenetreFactice([str(copie)])
    etat = api.choisir_dossier("dossier_copie_sauvegardes")
    assert etat["reglages"]["dossier_copie_sauvegardes"] == str(copie)
    assert api.reglages.copie_sauvegardes() == copie


def test_oublier_copie_sauvegardes(api: api_gui.Api, tmp_path: Path) -> None:
    copie = tmp_path / "copie"
    copie.mkdir()
    api.reglages.definir("dossier_copie_sauvegardes", str(copie))
    resultat = api.oublier_copie_sauvegardes()
    assert resultat["ok"] is True
    assert api.reglages.copie_sauvegardes() is None
    assert resultat["etat"]["reglages"]["dossier_copie_sauvegardes"] == ""


def test_ajouter_fichiers_et_depot(api: api_gui.Api, chemins: Chemins, tmp_path: Path) -> None:
    source = tmp_path / "depose.pdf"
    source.write_bytes(b"pdf")
    api._fenetre = FenetreFactice([str(source)])
    etat = api.ajouter_fichiers()
    assert etat["ajoutes"] == 1
    resultat = api.sur_depot(
        {"dataTransfer": {"files": [{"pywebviewFullPath": str(source)}]}}
    )
    assert resultat is not None
    assert resultat["ajoutes"] == 1
    assert api.sur_depot({"dataTransfer": {"files": []}}) is None


def test_reessayer_a_verifier(api: api_gui.Api, chemins: Chemins) -> None:
    pdf = chemins.a_verifier / "facture.pdf"
    pdf.write_bytes(b"pdf")
    (chemins.a_verifier / "facture_ANOMALIE.txt").write_text("erreur", encoding="utf-8")
    resultat = api.reessayer_a_verifier()
    assert resultat["deplaces"] == 1
    assert (chemins.entree / "facture.pdf").is_file()
    assert not (chemins.a_verifier / "facture_ANOMALIE.txt").exists()


def test_reessayer_a_verifier_ignore_les_factures_en_attente(
    api: api_gui.Api, chemins: Chemins
) -> None:
    base = BaseFactures(chemins.base_db)
    en_attente_pdf = chemins.a_verifier / "en-attente.pdf"
    en_attente_pdf.write_bytes(b"%PDF en attente")
    (chemins.a_verifier / "en-attente_ANOMALIE.txt").write_text(
        "erreur", encoding="utf-8"
    )
    base.enregistrer_a_valider(
        FactureExtraite(
            type_document="facture",
            fournisseur_brut="ACME SARL",
            numero_facture="F-2026-100",
            date_facture="2026-01-15",
            montant_ht=2500.0,
            ventilation_tva=[LigneTVA(taux=20.0, base_ht=2500.0, montant_tva=500.0)],
            montant_tva_total=500.0,
            montant_ttc=3000.0,
            est_un_avoir=False,
        ),
        empreinte="a" * 64,
        source="test",
        fichier_source="en-attente.pdf",
        motifs=["Montant élevé"],
        fichier_archive=str(en_attente_pdf),
    )
    autre = chemins.a_verifier / "illisible.pdf"
    autre.write_bytes(b"%PDF illisible")

    etat = api.etat_initial()
    assert etat["a_valider"] == 1
    assert etat["bilan"]["a_verifier"] == 1  # illisible.pdf seul, pas en-attente.pdf

    resultat = api.reessayer_a_verifier()
    assert resultat["deplaces"] == 1
    assert en_attente_pdf.is_file()
    assert (chemins.a_verifier / "en-attente_ANOMALIE.txt").is_file()
    assert not autre.exists()
    assert (chemins.entree / "illisible.pdf").is_file()
    assert resultat["etat"]["a_valider"] == 1
    assert resultat["etat"]["bilan"]["a_verifier"] == 0


def test_api_validation_humaine(
    api: api_gui.Api, chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)

    def creer_en_attente(
        numero: str, montant: float, pdf_nom: str, motifs: list[str] | None = None
    ) -> int:
        pdf = chemins.a_verifier / pdf_nom
        pdf.write_bytes(b"%PDF " + pdf_nom.encode("utf-8"))
        (chemins.a_verifier / (Path(pdf_nom).stem + "_ANOMALIE.txt")).write_text(
            "anomalie", encoding="utf-8"
        )
        return base.enregistrer_a_valider(
            FactureExtraite(
                type_document="facture",
                fournisseur_brut="ACME SARL",
                numero_facture=numero,
                date_facture="2026-01-15",
                montant_ht=montant,
                ventilation_tva=[
                    LigneTVA(taux=20.0, base_ht=montant, montant_tva=round(montant * 0.2, 2))
                ],
                montant_tva_total=round(montant * 0.2, 2),
                montant_ttc=round(montant * 1.2, 2),
                est_un_avoir=False,
            ),
            empreinte=sha256_fichier(pdf),
            source="test",
            fichier_source=pdf_nom,
            motifs=motifs or ["Motif de test"],
            fichier_archive=str(pdf),
        )

    id_valider = creer_en_attente("F-2026-901", 2500.0, "valider.pdf")
    id_corriger = creer_en_attente("F-2026-902", 100.0, "corriger.pdf")
    id_refuser = creer_en_attente("F-2026-903", 2500.0, "refuser.pdf")

    etat = api.etat_initial()
    assert etat["a_valider"] == 3
    assert etat["bilan"]["a_verifier"] == 0  # les 3 PDF sont déjà dans « À valider »
    liste = api.lister_factures_a_valider()
    assert liste["total"] == 3
    par_id = {facture["id"]: facture for facture in liste["factures"]}
    assert par_id[id_valider]["montant"] == 3000.0
    assert par_id[id_valider]["a_pdf"] is True
    assert par_id[id_valider]["motifs"] == ["Motif de test"]

    ouverts: list[Path] = []
    monkeypatch.setattr(api, "_ouvrir", lambda chemin: ouverts.append(chemin) or True)
    assert api.ouvrir_facture_a_valider(id_valider)["ok"] is True
    assert ouverts and ouverts[0].name == "valider.pdf"

    resultat = api.valider_facture(id_valider)
    assert resultat["ok"] is True
    assert resultat["etat"]["a_valider"] == 2
    assert base.compter() == 1

    resultat = api.corriger_facture_a_valider(
        id_corriger,
        "ACME SARL",
        "F-2026-902",
        "2026-01-15",
        "120,00",
        "FACTURE",
        "",
    )
    assert resultat["ok"] is True
    assert resultat["etat"]["a_valider"] == 1
    assert base.compter() == 2

    resultat = api.refuser_facture(id_refuser)
    assert resultat["ok"] is True
    assert resultat["etat"]["a_valider"] == 0
    assert base.compter() == 2
    assert (chemins.ecartes / "refuser.pdf").is_file()
    assert api.lister_factures_a_valider()["total"] == 0


def test_api_identite_exposee_et_corrigee_a_la_validation(
    api: api_gui.Api, chemins: Chemins
) -> None:
    base = BaseFactures(chemins.base_db)
    pdf = chemins.a_verifier / "identite.pdf"
    pdf.write_bytes(b"%PDF identite")
    facture = FactureExtraite(
        type_document="facture",
        fournisseur_brut="ACME SARL",
        numero_facture="F-2026-950",
        date_facture="2026-01-15",
        montant_ht=100.0,
        ventilation_tva=[LigneTVA(taux=20.0, base_ht=100.0, montant_tva=20.0)],
        montant_tva_total=20.0,
        montant_ttc=120.0,
        est_un_avoir=False,
        destinataire="AUTRE SOCIETE",
        siren="999888777",
        numero_tva="FR99988877701",
        iban="FR7699998888777766665555444",
    )
    identifiant = base.enregistrer_a_valider(
        facture,
        empreinte=sha256_fichier(pdf),
        source="test",
        fichier_source=pdf.name,
        motifs=["IBAN nouveau pour ce fournisseur"],
        fichier_archive=str(pdf),
    )
    liste = api.lister_factures_a_valider()
    assert liste["factures"][0]["destinataire"] == "AUTRE SOCIETE"
    assert liste["factures"][0]["siren"] == "999888777"
    assert liste["factures"][0]["numero_tva"] == "FR99988877701"
    assert liste["factures"][0]["iban"] == "FR7699998888777766665555444"

    resultat = api.corriger_facture_a_valider(
        identifiant,
        "ACME SARL",
        "F-2026-950",
        "2026-01-15",
        "120,00",
        "FACTURE",
        "",
        "",
        "MON ENTREPRISE SAS",
        "123456789",
        "FR12345678901",
        "FR7612345678901234567890123",
    )
    assert resultat["ok"] is True
    facture_lue = base.facture_par_entite("ACME SARL", "F-2026-950", "FACTURE")
    assert facture_lue is not None
    assert facture_lue.iban == "FR7612345678901234567890123"
    assert facture_lue.destinataire == "MON ENTREPRISE SAS"


def test_exporter_numbers(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(api_gui.copies_numbers, "exporter", lambda _chemins: None)
    assert api.exporter_numbers()["ok"] is True

    def echouer(_chemins: object) -> None:
        raise OSError("Numbers absent")

    monkeypatch.setattr(api_gui.copies_numbers, "exporter", echouer)
    assert api.exporter_numbers()["ok"] is False


def test_enregistrer_ia_et_repondre_questions(api: api_gui.Api) -> None:
    etat = api.enregistrer_ia("claude", "sk-test-123456789")
    assert etat["reglages"]["fournisseur_ia"] == "claude"
    assert api.reglages.cle_pour("claude") == "sk-test-123456789"


def test_corriger_facture(
    api: api_gui.Api,
    chemins: Chemins,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(api_gui.copies_numbers, "exporter", lambda _chemins: None)
    base = BaseFactures(chemins.base_db)
    identifiant = base.enregistrer(facture, "b" * 64, "test", "f.pdf")
    resultat = api.corriger_facture(
        identifiant, "ACME", "F-2026-009", "2026-01-16", "240,00"
    )
    assert resultat["ok"] is True
    assert base.obtenir(identifiant).montant_ttc == 240.0
    resultat_annulation = api.annuler_facture(identifiant)
    assert resultat_annulation["ok"] is True
    assert base.obtenir(identifiant) is None


def test_corriger_taux_tva_facture_signalee(
    api: api_gui.Api,
    chemins: Chemins,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(api_gui.copies_numbers, "exporter", lambda _chemins: None)
    base = BaseFactures(chemins.base_db)
    invalide = FactureExtraite(
        type_document="facture",
        fournisseur_brut="HOTEL DU MIDI",
        numero_facture="H-2026-007",
        date_facture="2026-02-03",
        montant_ht=100.0,
        ventilation_tva=[LigneTVA(taux=8.5, base_ht=100.0, montant_tva=8.5)],
        montant_tva_total=8.5,
        montant_ttc=108.5,
        est_un_avoir=False,
    )
    identifiant = base.enregistrer(invalide, "c" * 64, "test", "h.pdf")
    avant = base.obtenir(identifiant)

    refus = api.corriger_facture(
        identifiant,
        "HOTEL DU MIDI",
        "H-2026-007",
        "2026-02-03",
        "108,50",
        "FACTURE",
        "8,5",
    )
    assert refus["ok"] is False
    assert "compte comptable" in refus["message"]
    assert base.obtenir(identifiant) == avant

    resultat = api.corriger_facture(
        identifiant,
        "HOTEL DU MIDI",
        "H-2026-007",
        "2026-02-03",
        "108,50",
        "FACTURE",
        "20",
    )
    assert resultat["ok"] is True, resultat
    corrigee = base.obtenir(identifiant)
    assert corrigee is not None
    assert base.compter() == 1
    assert corrigee.montant_ttc == 108.5
    assert [ligne["taux"] for ligne in corrigee.ventilation] == [20.0]
    assert resultat["etat"]["avertissements_factures"] == []


def test_liens_gmail_et_boites(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(api_gui.webbrowser, "open", lambda _url: True)
    assert api.ouvrir_lien("https://example.com") is True
    assert api.ouvrir_lien("javascript:alert(1)") is False
    assert api.ouvrir_portail_agiris() is True
    assert api.ouvrir_lien_outlook() is True

    assert api.connecter_gmail("", "")["ok"] is False
    assert api.connecter_gmail("a@b.fr", "")["ok"] is False
    monkeypatch.setattr(
        api_gui.gmail_fetcher, "verifier_connexion", lambda _a, _m: (True, "ok")
    )
    assert api.connecter_gmail("a@b.fr", "secret")["ok"] is True
    assert api.deconnecter_gmail()["gmail"]["gmail_connecte"] is False
    assert api.definir_boite_active("gmail", False)["gmail"]["gmail_actif"] is False


def test_outlook(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    def non_configure(_identifiant: str) -> dict[str, object]:
        raise api_gui.outlook_fetcher.OutlookNonConfigure("absent")

    monkeypatch.setattr(api_gui.outlook_fetcher, "demander_code", non_configure)
    assert api.connecter_outlook()["demarre"] is False

    monkeypatch.setattr(
        api_gui.outlook_fetcher,
        "demander_code",
        lambda _identifiant: {"user_code": "ABC", "verification_uri": "https://x"},
    )
    monkeypatch.setattr(api_gui.webbrowser, "open", lambda _url: True)
    monkeypatch.setattr(api_gui, "threading", type("T", (), {"Thread": lambda **_k: type("F", (), {"start": lambda self: None})()}))
    monkeypatch.setattr(
        api_gui.outlook_fetcher,
        "attendre_autorisation",
        lambda _code, _identifiant: {"adresse": "moi@example.com"},
    )
    resultat = api.connecter_outlook()
    assert resultat["demarre"] is True
    assert api._outlook_en_cours is True
    api._attendre_outlook(
        {"user_code": "ABC", "verification_uri": "https://x"}, "client"
    )
    assert api._outlook_en_cours is False

    monkeypatch.setattr(api_gui.outlook_fetcher, "dossiers_disponibles", lambda: [{"id": "inbox"}])
    assert api.dossiers_outlook()["ok"] is True
    assert api.definir_dossiers_outlook([])["ok"] is False
    assert api.definir_dossiers_outlook(
        [{"id": "inbox", "nom": "Boîte de réception"}]
    )["ok"] is True
    assert api_gui.outlook_fetcher.dossiers_surveilles() == [
        {"id": "inbox", "nom": "Boîte de réception"}
    ]
    assert api.enregistrer_outlook("client")["reglages"]["outlook_client_id"] == "client"
    assert api.deconnecter_outlook()["reglages"]


def test_rechercher_et_importer(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(api.reglages, "boite_active", lambda _nom: False)
    assert api.rechercher_factures()["ok"] is False
    monkeypatch.setattr(api.reglages, "boite_active", lambda _nom: True)
    monkeypatch.setattr(api_gui.gmail_fetcher, "recuperer_factures", lambda *_a, **_k: [Path("a")])
    monkeypatch.setattr(api_gui.outlook_fetcher, "recuperer_factures", lambda *_a, **_k: [Path("b")])
    resultat = api.rechercher_factures()
    assert resultat["recuperes"] == 2

    api._fenetre = FenetreFactice([str(Path("tableau.xlsx"))])
    monkeypatch.setattr(api_gui.import_excel, "importer", lambda *_a, **_k: {"ajoutees": 1})
    monkeypatch.setattr(api_gui.excel_manager, "synchroniser", lambda *_a, **_k: None)
    monkeypatch.setattr(api_gui.export_comptable, "preparer", lambda *_a, **_k: {"avertissements": []})
    assert api.importer_tableau()["ok"] is True


def test_reinitialiser_et_tri(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(
        api_gui.reinitialisation, "reinitialiser", lambda _chemins: {"nom_dossier": "x"}
    )
    resultat = api.reinitialiser_donnees()
    assert resultat["ok"] is True

    pousses: list[tuple[str, dict[str, object]]] = []
    monkeypatch.setattr(api, "_pousser", lambda fonction, charge: pousses.append((fonction, charge)))
    monkeypatch.setattr(api, "exporter_numbers", lambda: {"ok": True})
    monkeypatch.setattr(api_gui.pipeline, "executer", lambda **_k: api_gui.pipeline.Bilan())
    api._executer_tri(False)
    assert pousses[-1][0] == "triTermine"
    assert api._en_cours is False

    monkeypatch.setattr(api_gui.planificateur, "activer", lambda _h, _m: (True, "ok"))
    monkeypatch.setattr(api_gui.planificateur, "desactiver", lambda: (True, "ok"))
    assert api.activer_tri_auto()["ok"] is True
    assert api.desactiver_tri_auto()["ok"] is True


def test_suivi_des_paiements_et_recherche(
    api: api_gui.Api, chemins: Chemins
) -> None:
    base = BaseFactures(chemins.base_db)
    aujourd_hui = date.today()

    def enregistrer(
        numero: str,
        *,
        echeance: str = "",
        paiement: str = "",
        avoir: bool = False,
    ) -> int:
        modele = FactureExtraite(
            type_document="avoir" if avoir else "facture",
            fournisseur_brut="ACME SARL",
            numero_facture=numero,
            date_facture="2026-01-15",
            montant_ht=100.0,
            ventilation_tva=[LigneTVA(taux=20.0, base_ht=100.0, montant_tva=20.0)],
            montant_tva_total=20.0,
            montant_ttc=120.0,
            est_un_avoir=avoir,
            date_echeance=echeance,
        )
        identifiant = base.enregistrer(
            modele, f"{numero:0>64}"[:64], "test", f"{numero}.pdf"
        )
        if echeance or paiement:
            base.mettre_a_jour_paiement(
                identifiant, date_echeance=echeance, date_paiement=paiement
            )
        return identifiant

    en_retard = enregistrer("F-RETARD", echeance="2026-01-31")
    payee = enregistrer(
        "F-PAYEE", echeance="2026-01-20", paiement="2026-01-25"
    )
    future = enregistrer(
        "F-FUTURE", echeance=(aujourd_hui + timedelta(days=30)).isoformat()
    )
    avoir = enregistrer("AV-1", avoir=True)
    base.mettre_a_jour_paiement(avoir, date_echeance="2026-01-01", date_paiement="")

    etat = api.etat_initial()
    assert etat["paiements"]["total"] == 1
    assert etat["paiements"]["montant_total"] == 120.0
    ligne = etat["paiements"]["factures"][0]
    assert ligne["id"] == en_retard
    assert ligne["numero"] == "F-RETARD"
    assert ligne["date_echeance"] == "2026-01-31"
    assert ligne["jours_retard"] == (aujourd_hui - date(2026, 1, 31)).days
    assert ligne["a_pdf"] is False

    resultats = {
        item["id"]: item
        for item in api.rechercher_dans_mes_factures("")["resultats"]
    }
    assert resultats[en_retard]["statut"] == "en_retard"
    assert resultats[en_retard]["en_retard"] is True
    assert resultats[en_retard]["payee"] is False
    assert resultats[en_retard]["jours_retard"] > 0
    assert resultats[en_retard]["date_echeance"] == "2026-01-31"
    assert resultats[en_retard]["date_paiement"] == ""
    assert resultats[payee]["statut"] == "payee"
    assert resultats[payee]["payee"] is True
    assert resultats[payee]["en_retard"] is False
    assert resultats[payee]["date_paiement"] == "2026-01-25"
    assert resultats[future]["statut"] == "a_payer"
    assert resultats[future]["en_retard"] is False
    assert resultats[avoir]["statut"] == "avoir"
    assert resultats[avoir]["payee"] is False
    assert resultats[avoir]["en_retard"] is False

    def identifiants(texte: str) -> set[int]:
        return {
            item["id"]
            for item in api.rechercher_dans_mes_factures(texte)["resultats"]
        }

    assert identifiants("en retard") == {en_retard}
    assert identifiants("payee") == {payee}
    assert identifiants("payée") == {payee}
    assert en_retard in identifiants("a payer")
    assert future in identifiants("à payer")
    assert payee not in identifiants("à payer")
    assert identifiants("avoir") == {avoir}


def _facture_pour_recherche(
    numero: str,
    fournisseur: str,
    date_facture: str,
    ht: float,
    tva: float,
    ttc: float,
    *,
    avoir: bool = False,
) -> FactureExtraite:
    return FactureExtraite(
        type_document="avoir" if avoir else "facture",
        fournisseur_brut=fournisseur,
        numero_facture=numero,
        date_facture=date_facture,
        montant_ht=ht,
        ventilation_tva=[LigneTVA(taux=20.0, base_ht=ht, montant_tva=tva)],
        montant_tva_total=tva,
        montant_ttc=ttc,
        est_un_avoir=avoir,
    )


def _enregistrer_pour_recherche(
    base: BaseFactures, facture: FactureExtraite, archive: str = ""
) -> int:
    identifiant = base.enregistrer(
        facture,
        f"{facture.numero_facture:0>64}"[:64],
        "test",
        f"{facture.numero_facture}.pdf",
    )
    if archive:
        base.definir_archive(identifiant, archive)
    return identifiant


def _date_feuille(valeur: object) -> object:
    return valeur.date() if isinstance(valeur, datetime) else valeur


def test_rechercher_dans_mes_factures_filtres(
    api: api_gui.Api, chemins: Chemins
) -> None:
    base = BaseFactures(chemins.base_db)
    archives = Path(chemins.archives)
    archives.mkdir(parents=True, exist_ok=True)
    pdf_present = archives / "facture.pdf"
    pdf_present.write_bytes(b"%PDF-1.4")
    pdf_hors_archives = Path(chemins.entree) / "hors.pdf"
    pdf_hors_archives.parent.mkdir(parents=True, exist_ok=True)
    pdf_hors_archives.write_bytes(b"%PDF-1.4")

    a1 = _enregistrer_pour_recherche(
        base,
        _facture_pour_recherche("F-A1", "ACME", "2026-01-10", 100, 20, 120),
        str(pdf_present.resolve()),
    )
    a2 = _enregistrer_pour_recherche(
        base,
        _facture_pour_recherche("F-A2", "ACME", "2026-02-15", 200, 40, 240),
        str(pdf_hors_archives.resolve()),
    )
    b1 = _enregistrer_pour_recherche(
        base,
        _facture_pour_recherche("F-B1", "BIHR", "2026-02-20", 160, 32, 192),
    )
    b2 = _enregistrer_pour_recherche(
        base,
        _facture_pour_recherche(
            "AV-B2", "BIHR", "2026-03-01", 50, 10, 60, avoir=True
        ),
        str(pdf_present.resolve()),
    )
    c1 = _enregistrer_pour_recherche(
        base,
        _facture_pour_recherche("F-C1", "MOTOSERVICE", "2026-03-05", 500, 100, 600),
        str(pdf_present.resolve()),
    )

    def ids(texte: str = "", filtres: dict[str, object] | None = None) -> list[int]:
        reponse = api.rechercher_dans_mes_factures(texte, filtres)  # type: ignore[arg-type]
        assert not reponse.get("erreur"), reponse
        return [ligne["id"] for ligne in reponse["resultats"]]

    reponse = api.rechercher_dans_mes_factures("")
    assert reponse["total"] == 5
    assert reponse["total_filtres"] == 5
    assert reponse["tronque"] is False
    assert reponse["fournisseurs"] == ["ACME", "BIHR", "MOTOSERVICE"]
    assert [ligne["id"] for ligne in reponse["resultats"]] == [c1, b2, b1, a2, a1]
    par_id = {ligne["id"]: ligne for ligne in reponse["resultats"]}
    assert par_id[a1]["a_pdf"] is True
    assert par_id[a2]["a_pdf"] is False
    assert par_id[b1]["a_pdf"] is False
    assert par_id[b2]["a_pdf"] is True
    assert par_id[c1]["a_pdf"] is True
    assert par_id[b2]["montant"] == -60.0

    assert ids(filtres={"fournisseur": "BIHR"}) == [b2, b1]
    assert ids(filtres={"fournisseur": "acme"}) == [a2, a1]
    assert ids(filtres={"date_debut": "2026-02-01", "date_fin": "2026-02-28"}) == [b1, a2]
    assert ids(filtres={"date_debut": "15/02/2026", "date_fin": "20/02/2026"}) == [b1, a2]
    assert ids(filtres={"date_debut": "20/02/2026"}) == [c1, b2, b1]
    assert ids(filtres={"date_fin": "2026-01-31"}) == [a1]
    assert ids(filtres={"type_document": "AVOIR"}) == [b2]
    assert ids(filtres={"type_document": "facture"}) == [c1, b1, a2, a1]
    assert ids(filtres={"montant_min": "190", "montant_max": "600"}) == [c1, b1, a2]
    assert ids(filtres={"montant_min": "1 000"}) == []
    assert ids(filtres={"montant_min": "240,00", "montant_max": "240"}) == [a2]
    assert ids(filtres={"type_document": "AVOIR", "montant_min": "60", "montant_max": "60"}) == [b2]
    assert ids(filtres={"pdf": "avec"}) == [c1, b2, a1]
    assert ids(filtres={"pdf": "sans"}) == [b1, a2]
    assert ids(
        filtres={
            "fournisseur": "ACME",
            "date_debut": "2026-02-01",
            "date_fin": "2026-12-31",
            "type_document": "FACTURE",
            "montant_min": "200",
            "montant_max": "300",
            "pdf": "sans",
        }
    ) == [a2]
    assert ids("f-a2") == [a2]
    assert ids("bihr fevrier") == [b1]
    assert ids("acme", {"pdf": "avec"}) == [a1]

    with_pdf = api.rechercher_dans_mes_factures("", {"pdf": "avec"})  # type: ignore[arg-type]
    assert with_pdf["total"] == 5
    assert with_pdf["total_filtres"] == 3
    assert with_pdf["fournisseurs"] == ["ACME", "BIHR", "MOTOSERVICE"]

    for filtres, fragment in [
        ({"date_debut": "mauvaise"}, "début"),
        ({"date_fin": "mauvaise"}, "fin"),
        ({"date_debut": "2026-03-01", "date_fin": "2026-02-01"}, "avant"),
        ({"type_document": "DEVIS"}, "type"),
        ({"montant_min": "abc"}, "minimum"),
        ({"montant_min": "-5"}, "minimum"),
        ({"montant_max": "nan"}, "maximum"),
        ({"montant_min": "200", "montant_max": "100"}, "inférieur"),
        ({"pdf": "peut-être"}, "PDF"),
    ]:
        erreur = api.rechercher_dans_mes_factures("", filtres)  # type: ignore[arg-type]
        assert "erreur" in erreur and fragment in erreur["erreur"]
        assert erreur["total"] == 5
        assert erreur["total_filtres"] == 0
        assert erreur["resultats"] == []
        assert erreur["fournisseurs"] == ["ACME", "BIHR", "MOTOSERVICE"]


def test_recherche_et_export_au_dela_de_80(
    api: api_gui.Api, chemins: Chemins, tmp_path: Path
) -> None:
    base = BaseFactures(chemins.base_db)
    for index in range(82):
        _enregistrer_pour_recherche(
            base,
            _facture_pour_recherche(
                f"F-{index + 1:03d}",
                f"FOURNISSEUR {index // 10}",
                f"2026-01-{(index % 28) + 1:02d}",
                10,
                2,
                12,
            ),
        )

    reponse = api.rechercher_dans_mes_factures("", {"type_document": "FACTURE"})  # type: ignore[arg-type]
    assert reponse["total"] == 82
    assert reponse["total_filtres"] == 82
    assert len(reponse["resultats"]) == 80
    assert reponse["tronque"] is True

    destination = tmp_path / "selection-complete"
    resultat = api.exporter_selection_factures(
        "", {"type_document": "FACTURE"}, chemin=str(destination)  # type: ignore[arg-type]
    )
    assert resultat["ok"] is True, resultat
    assert resultat["nombre"] == 82
    fichier = Path(resultat["chemin"])
    assert fichier == destination.with_suffix(".xlsx")
    classeur = load_workbook(fichier)
    feuille = classeur.active
    assert feuille.max_row == 84
    numeros = [feuille.cell(row=index, column=3).value for index in range(2, 84)]
    assert len(numeros) == 82
    assert len(set(numeros)) == 82
    assert feuille.cell(row=84, column=1).value == "TOTAL"
    assert feuille.cell(row=84, column=5).value == "=SUM(E2:E83)"


def test_exporter_selection_factures_api(
    api: api_gui.Api, chemins: Chemins, tmp_path: Path
) -> None:
    base = BaseFactures(chemins.base_db)
    archives = Path(chemins.archives)
    archives.mkdir(parents=True, exist_ok=True)
    pdf_present = archives / "facture.pdf"
    pdf_present.write_bytes(b"%PDF-1.4")
    archive_ok = str(pdf_present.resolve())

    payee = _enregistrer_pour_recherche(
        base,
        _facture_pour_recherche("F-PAYEE", "ACME", "2026-01-15", 100, 20, 120),
        archive_ok,
    )
    base.mettre_a_jour_paiement(
        payee, date_echeance="2026-01-31", date_paiement="2026-02-01"
    )
    en_retard = _enregistrer_pour_recherche(
        base,
        _facture_pour_recherche("F-RETARD", "ACME", "2026-02-10", 200, 40, 240),
    )
    base.mettre_a_jour_paiement(
        en_retard, date_echeance="2020-01-20", date_paiement=""
    )
    a_payer = _enregistrer_pour_recherche(
        base,
        _facture_pour_recherche("F-A-PAYER", "BIHR", "2026-03-05", 80, 16, 96),
        archive_ok,
    )
    avoir = _enregistrer_pour_recherche(
        base,
        _facture_pour_recherche(
            "AV-1", "ADIDAS", "2026-03-10", 50, 10, 60, avoir=True
        ),
        archive_ok,
    )

    # Export filtre : seulement la facture ACME sans PDF.
    destination = tmp_path / "controle-acme"
    resultat = api.exporter_selection_factures(
        "",
        {"fournisseur": "ACME", "pdf": "sans"},  # type: ignore[arg-type]
        chemin=str(destination),
    )
    assert resultat["ok"] is True, resultat
    assert resultat["annule"] is False
    assert resultat["nombre"] == 1
    fichier = Path(resultat["chemin"])
    assert fichier.exists()
    assert "1 facture exportée" in resultat["message"]
    classeur = load_workbook(fichier)
    feuille = classeur.active
    assert feuille.title == "Sélection"
    assert [cellule.value for cellule in feuille[1]] == [
        "Date",
        "Fournisseur",
        "Numéro de facture",
        "Type",
        "Montant HT",
        "TVA",
        "Montant TTC",
        "Date d'échéance",
        "Statut",
        "Jours de retard",
        "Date de paiement",
        "PDF",
    ]
    assert feuille.max_row == 3
    assert _date_feuille(feuille.cell(row=2, column=1).value) == date(2026, 2, 10)
    assert feuille.cell(row=2, column=2).value == "ACME"
    assert feuille.cell(row=2, column=3).value == "F-RETARD"
    assert feuille.cell(row=2, column=4).value == "FACTURE"
    assert feuille.cell(row=2, column=5).value == 200
    assert feuille.cell(row=2, column=6).value == 40
    assert feuille.cell(row=2, column=7).value == 240
    assert _date_feuille(feuille.cell(row=2, column=8).value) == date(2020, 1, 20)
    assert feuille.cell(row=2, column=9).value == "En retard"
    assert isinstance(feuille.cell(row=2, column=10).value, int)
    assert feuille.cell(row=2, column=10).value > 0
    assert feuille.cell(row=2, column=11).value is None
    assert feuille.cell(row=2, column=12).value == "Introuvable"
    assert feuille.cell(row=3, column=1).value == "TOTAL"
    assert feuille.cell(row=3, column=5).value == "=SUM(E2:E2)"
    assert feuille.cell(row=3, column=7).value == "=SUM(G2:G2)"
    assert feuille.auto_filter.ref == "A1:L2"

    # Export via le selecteur natif : toutes les factures, statuts et dates.
    api._fenetre = FenetreFactice([str(tmp_path / "dialogue.xlsx")])
    resultat = api.exporter_selection_factures(
        "", {"type_document": "FACTURE"}  # type: ignore[arg-type]
    )
    assert resultat["ok"] is True, resultat
    assert resultat["nombre"] == 3
    assert "3 factures exportées" in resultat["message"]
    classeur = load_workbook(Path(resultat["chemin"]))
    feuille = classeur.active
    assert feuille.max_row == 5
    lignes = {
        feuille.cell(row=index, column=3).value: index for index in range(2, 5)
    }
    assert set(lignes) == {"F-A-PAYER", "F-RETARD", "F-PAYEE"}
    ligne_a_payer = lignes["F-A-PAYER"]
    ligne_retard = lignes["F-RETARD"]
    ligne_payee = lignes["F-PAYEE"]
    assert feuille.cell(row=ligne_a_payer, column=9).value == "À payer"
    assert feuille.cell(row=ligne_retard, column=9).value == "En retard"
    assert feuille.cell(row=ligne_payee, column=9).value == "Payée"
    assert _date_feuille(feuille.cell(row=ligne_payee, column=11).value) == date(
        2026, 2, 1
    )
    assert feuille.cell(row=ligne_payee, column=12).value == "Présent"
    assert feuille.cell(row=ligne_retard, column=12).value == "Introuvable"
    assert feuille.cell(row=ligne_a_payer, column=10).value is None
    assert feuille.cell(row=ligne_payee, column=10).value is None

    # Un avoir : montants negatifs, statut Avoir, pas de dates de paiement.
    resultat_avoir = api.exporter_selection_factures(
        "",
        {"type_document": "AVOIR"},  # type: ignore[arg-type]
        chemin=str(tmp_path / "avoirs.xlsx"),
    )
    assert resultat_avoir["ok"] is True, resultat_avoir
    feuille = load_workbook(Path(resultat_avoir["chemin"])).active
    assert feuille.cell(row=2, column=2).value == "ADIDAS"
    assert feuille.cell(row=2, column=4).value == "AVOIR"
    assert feuille.cell(row=2, column=5).value == -50
    assert feuille.cell(row=2, column=6).value == -10
    assert feuille.cell(row=2, column=7).value == -60
    assert feuille.cell(row=2, column=9).value == "Avoir"
    assert feuille.cell(row=2, column=10).value is None
    assert feuille.cell(row=2, column=11).value is None
    assert feuille.cell(row=2, column=12).value == "Présent"

    # Annulation du selecteur : aucun fichier, aucune erreur.
    api._fenetre = FenetreFactice([])
    annule = api.exporter_selection_factures("", {"type_document": "FACTURE"})  # type: ignore[arg-type]
    assert annule == {"ok": False, "annule": True, "message": ""}

    # Filtres invalides, selection vide et dossier introuvable.
    invalide = api.exporter_selection_factures("", {"date_debut": "mauvaise"})  # type: ignore[arg-type]
    assert invalide["ok"] is False and invalide["annule"] is False
    assert "date de début" in invalide["message"]
    vide = api.exporter_selection_factures(
        "", {"fournisseur": "INCONNU"}, chemin=str(tmp_path / "vide.xlsx")  # type: ignore[arg-type]
    )
    assert vide["ok"] is False and "Aucune facture" in vide["message"]
    assert not (tmp_path / "vide.xlsx").exists()
    dossier_absent = api.exporter_selection_factures(
        "",
        {},
        chemin=str(tmp_path / "absent" / "export.xlsx"),
    )
    assert dossier_absent["ok"] is False
    assert "dossier" in dossier_absent["message"].lower()
    dossier_bloque = tmp_path / "bloque.xlsx"
    dossier_bloque.mkdir()
    bloquee = api.exporter_selection_factures("", {}, chemin=str(dossier_bloque))
    assert bloquee["ok"] is False
    assert "dossier" in bloquee["message"].lower()
    api._fenetre = None
    sans_fenetre = api.exporter_selection_factures("", {})
    assert sans_fenetre["ok"] is False
    assert "fenêtre" in sans_fenetre["message"]
    assert avoir > 0 and a_payer > 0


def test_export_selection_texte_formules_et_nom_avec_point(
    api: api_gui.Api, chemins: Chemins, tmp_path: Path
) -> None:
    base = BaseFactures(chemins.base_db)
    _enregistrer_pour_recherche(
        base,
        _facture_pour_recherche("=2+2", "ACME", "2026-04-01", 10, 2, 12),
    )
    destination = tmp_path / "cloture 2026.12"
    resultat = api.exporter_selection_factures("", {}, chemin=str(destination))
    assert resultat["ok"] is True, resultat
    fichier = Path(resultat["chemin"])
    assert fichier == tmp_path / "cloture 2026.12.xlsx"
    feuille = load_workbook(fichier).active
    cellule_numero = feuille.cell(row=2, column=3)
    assert cellule_numero.value == "=2+2"
    assert cellule_numero.data_type == "s"

    factures = base.toutes_les_factures()
    assert len(factures) == 1
    suivi = api_gui.excel_manager.ecrire_suivi_factures(
        [replace(factures[0], fournisseur="=ACME")], tmp_path / "suivi.xlsx"
    )
    feuille_suivi = load_workbook(suivi).active
    for colonne, attendu in ((2, "=ACME"), (3, "=2+2")):
        cellule = feuille_suivi.cell(row=2, column=colonne)
        assert cellule.value == attendu
        assert cellule.data_type == "s"


def test_modifier_paiement_facture_api(
    api: api_gui.Api, chemins: Chemins
) -> None:
    base = BaseFactures(chemins.base_db)
    facture = FactureExtraite(
        type_document="facture",
        fournisseur_brut="ACME SARL",
        numero_facture="F-PAIEMENT",
        date_facture="2026-01-15",
        montant_ht=100.0,
        ventilation_tva=[LigneTVA(taux=20.0, base_ht=100.0, montant_tva=20.0)],
        montant_tva_total=20.0,
        montant_ttc=120.0,
        est_un_avoir=False,
        date_echeance="2026-01-31",
    )
    identifiant = base.enregistrer(facture, "1" * 64, "test", "f.pdf")

    resultat = api.modifier_paiement_facture(identifiant, "2026-01-31", "2026-02-01")
    assert resultat["ok"] is True
    assert "01/02/2026" in resultat["message"]
    assert resultat["etat"]["paiements"]["total"] == 0
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert (lue.date_echeance, lue.date_paiement) == ("2026-01-31", "2026-02-01")

    resultat = api.modifier_paiement_facture(identifiant, "2026-01-31", "")
    assert resultat["ok"] is True
    assert "à payer" in resultat["message"]
    assert resultat["etat"]["paiements"]["total"] == 1
    assert resultat["etat"]["paiements"]["factures"][0]["id"] == identifiant

    demain = (date.today() + timedelta(days=1)).isoformat()
    resultat = api.modifier_paiement_facture(identifiant, "2026-01-31", demain)
    assert resultat["ok"] is False
    assert resultat["etat"] is None
    assert base.obtenir(identifiant).date_paiement == ""  # type: ignore[union-attr]

    resultat = api.modifier_paiement_facture(identifiant, "invalide", "")
    assert resultat["ok"] is False
    resultat = api.modifier_paiement_facture(999, "", "")
    assert resultat["ok"] is False

    avoir = facture.model_copy(
        update={
            "numero_facture": "AV-PAIEMENT",
            "type_document": "avoir",
            "est_un_avoir": True,
            "date_echeance": "",
        }
    )
    id_avoir = base.enregistrer(avoir, "2" * 64, "test", "avoir.pdf")
    resultat = api.modifier_paiement_facture(id_avoir, "", "2026-02-01")
    assert resultat["ok"] is False
    assert "avoir" in resultat["message"]


def test_corriger_facture_avec_paiement(
    api: api_gui.Api,
    chemins: Chemins,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(api_gui.copies_numbers, "exporter", lambda _chemins: None)
    base = BaseFactures(chemins.base_db)
    identifiant = base.enregistrer(facture, "3" * 64, "test", "f.pdf")

    resultat = api.corriger_facture(
        identifiant,
        "ACME SARL",
        "F-2026-001",
        "2026-01-15",
        "120,00",
        "FACTURE",
        "",
        "2026-01-31",
        "2026-02-01",
    )
    assert resultat["ok"] is True, resultat
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert (lue.date_echeance, lue.date_paiement) == ("2026-01-31", "2026-02-01")
    assert resultat["etat"]["paiements"]["total"] == 0

    # Un appel sans les dates de paiement garde les valeurs enregistrees.
    resultat = api.corriger_facture(
        identifiant, "ACME SARL", "F-2026-001", "2026-01-15", "120,00"
    )
    assert resultat["ok"] is True, resultat
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert (lue.date_echeance, lue.date_paiement) == ("2026-01-31", "2026-02-01")

    demain = (date.today() + timedelta(days=1)).isoformat()
    resultat = api.corriger_facture(
        identifiant,
        "ACME SARL",
        "F-2026-001",
        "2026-01-15",
        "120,00",
        "FACTURE",
        "",
        "2026-01-31",
        demain,
    )
    assert resultat["ok"] is False
    assert base.obtenir(identifiant).date_paiement == "2026-02-01"  # type: ignore[union-attr]


def test_mes_factures_et_ouverture(
    api: api_gui.Api, chemins: Chemins, facture: FactureExtraite, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    identifiant = base.enregistrer(facture, "c" * 64, "test", "f.pdf")
    assert api._texte_recherche("Société") == "societe"
    assert api._mois_francais("2026-11-05") == "novembre 2026"
    assert api._mois_francais("invalide") == ""
    resultat = api.rechercher_dans_mes_factures("acme")
    assert resultat["total"] == 1
    assert resultat["resultats"][0]["id"] == identifiant
    assert api.ouvrir_facture(identifiant)["ok"] is False
    assert api.ouvrir_paire(identifiant, 999)["ok"] is False

    monkeypatch.setattr(api_gui.subprocess, "Popen", lambda *_a, **_k: None)
    assert api._ouvrir(chemins.entree) is True
    assert api.ouvrir_element("dossier_entree") is True
    assert api.ouvrir_element("inconnu") is True


def test_sauvegarde_manuelle(
    api: api_gui.Api, chemins: Chemins, facture: FactureExtraite, monkeypatch: pytest.MonkeyPatch
) -> None:
    BaseFactures(chemins.base_db).enregistrer(facture, "d" * 64, "test", "f.pdf")
    monkeypatch.setattr(api_gui.sauvegarde, "creer", lambda _chemins: (chemins.comptable, 4))
    resultat = api.sauvegarder_maintenant()
    assert resultat["ok"] is True


def test_la_copie_manuelle_se_fait_apres_le_verrou(
    api: api_gui.Api,
    chemins: Chemins,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    api.reglages.definir("dossier_copie_sauvegardes", str(tmp_path / "copies"))
    chemins.comptable.mkdir(parents=True, exist_ok=True)
    monkeypatch.setattr(api_gui, "Verrou", VerrouFactice)
    monkeypatch.setattr(
        api_gui.sauvegarde, "creer", lambda _chemins: (chemins.comptable, 4)
    )
    vus: list[bool] = []

    def demande(
        source: Path,
        _chemins: Chemins,
        nom_copie: str = "",
        racine: Path | None = None,
    ) -> bool:
        vus.append(VerrouFactice.actif)
        sauvegarde.oublier_source_copie(source)
        return True

    monkeypatch.setattr(api_gui.sauvegarde, "demander_copie", demande)
    resultat = api.sauvegarder_maintenant()
    assert resultat["ok"] is True
    assert "arrière-plan" in resultat["message"]
    assert vus == [False]
    assert not list(tmp_path.glob(".copie-*"))


def test_le_bouton_de_sauvegarde_ne_bloque_pas_sur_une_copie_lente(
    api: api_gui.Api,
    chemins: Chemins,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    api.reglages.definir("dossier_copie_sauvegardes", str(tmp_path / "copies"))
    chemins.comptable.mkdir(parents=True, exist_ok=True)
    (chemins.comptable / "facture.pdf").write_bytes(b"%PDF")
    monkeypatch.setattr(
        api_gui.sauvegarde, "creer", lambda _chemins: (chemins.comptable, 1)
    )
    commence = threading.Event()
    fini = threading.Event()

    def copie_lente(
        _source: Path,
        _chemins: Chemins,
        nom_copie: str = "",
        racine: Path | None = None,
    ) -> str:
        commence.set()
        assert fini.wait(10.0)
        return ""

    monkeypatch.setattr(api_gui.sauvegarde, "copier_si_configure", copie_lente)
    minuteur = threading.Timer(2.0, fini.set)
    minuteur.start()
    try:
        debut = time.monotonic()
        resultat = api.sauvegarder_maintenant()
        duree = time.monotonic() - debut
    finally:
        minuteur.cancel()
        fini.set()
    assert resultat["ok"] is True
    assert "arrière-plan" in resultat["message"]
    assert duree < 1.0
    assert commence.wait(5.0)
    sauvegarde.attendre_copies()


def test_la_copie_hebdomadaire_se_fait_apres_le_verrou(
    api: api_gui.Api,
    chemins: Chemins,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    BaseFactures(chemins.base_db)
    api.reglages.definir("dossier_copie_sauvegardes", str(tmp_path / "copies"))
    chemins.comptable.mkdir(parents=True, exist_ok=True)
    monkeypatch.setattr(api_gui, "Verrou", VerrouFactice)
    monkeypatch.setattr(
        api_gui.sauvegarde, "si_besoin", lambda *_args, **_kwargs: chemins.comptable
    )
    vus: list[bool] = []

    def demande(
        source: Path,
        _chemins: Chemins,
        nom_copie: str = "",
        racine: Path | None = None,
    ) -> bool:
        vus.append(VerrouFactice.actif)
        sauvegarde.oublier_source_copie(source)
        return True

    monkeypatch.setattr(api_gui.sauvegarde, "demander_copie", demande)
    resultat = api.sauvegarde_hebdomadaire()
    assert resultat["creee"] is True
    assert "arrière-plan" in resultat["message"]
    assert vus == [False]
    assert not list(tmp_path.glob(".copie-*"))


def test_enregistrer_copie_cle(
    api: api_gui.Api, tmp_path: Path
) -> None:
    source = tmp_path / "secret.txt"
    source.write_text("x", encoding="utf-8")
    chiffrement_sauvegarde.chiffrer(source, tmp_path / "secret.enc")
    dossier = tmp_path / "cle-copie"
    dossier.mkdir()
    api._fenetre = FenetreFactice([str(dossier)])

    resultat = api.enregistrer_copie_cle()

    assert resultat["ok"] is True
    fichier = Path(resultat["chemin"])
    assert fichier.parent == dossier
    assert fichier.name.startswith("cle_sauvegarde-")
    assert fichier.suffix == ".bin"
    assert fichier.read_bytes() == chiffrement_sauvegarde.CLE.read_bytes()
    assert (fichier.stat().st_mode & 0o777) == 0o600
    assert "secret" in resultat["message"]


def test_enregistrer_copie_cle_refuse_le_dossier_des_copies(
    api: api_gui.Api, tmp_path: Path
) -> None:
    dossier = tmp_path / "copies"
    dossier.mkdir()
    api.reglages.definir("dossier_copie_sauvegardes", str(dossier))
    api._fenetre = FenetreFactice([str(dossier)])

    resultat = api.enregistrer_copie_cle()

    assert resultat["ok"] is False
    assert "séparé" in resultat["message"]
    assert not list(dossier.iterdir())


def test_enregistrer_copie_cle_sans_cle(
    api: api_gui.Api, tmp_path: Path
) -> None:
    dossier = tmp_path / "cle-copie"
    dossier.mkdir()
    api._fenetre = FenetreFactice([str(dossier)])

    resultat = api.enregistrer_copie_cle()

    assert resultat["ok"] is False
    assert "absente" in resultat["message"]
    assert not list(dossier.iterdir())


def test_le_resultat_de_la_copie_est_pousse(api: api_gui.Api) -> None:
    fenetre = FenetreFactice()
    api._fenetre = fenetre
    api._page_prete = True

    api._sur_resultat_copie({"ok": True, "message": "Copie terminée."})

    assert any("copieSauvegarde" in script for script in fenetre.scripts)
    assert any("Copie terminée." in script for script in fenetre.scripts)


def test_le_resultat_de_la_copie_attend_la_page(
    api: api_gui.Api, monkeypatch: pytest.MonkeyPatch
) -> None:
    resultat = {"ok": True, "message": "Copie terminée."}
    api._fenetre = None

    api._sur_resultat_copie(resultat)

    assert api._resultats_copie_en_attente == [resultat]
    fenetre = FenetreFactice()
    api.attacher(fenetre)
    monkeypatch.setattr(api, "compter_fichiers", lambda: 0)
    monkeypatch.setattr(api, "_etat", lambda: {})
    api.etat_initial()

    assert any("copieSauvegarde" in script for script in fenetre.scripts)
    assert api._resultats_copie_en_attente == []


def test_l_api_branche_le_resultat_de_la_copie(
    chemins: Chemins, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    instance = api_gui.Api()
    vus: list[tuple[str, dict[str, object]]] = []
    monkeypatch.setattr(
        instance,
        "_pousser",
        lambda fonction, charge: vus.append((fonction, charge)),
    )
    instance._fenetre = object()
    instance._page_prete = True
    source = tmp_path / ".copie-test"
    source.mkdir()
    destination = replace(chemins, copie_sauvegardes=tmp_path / "copie")
    monkeypatch.setattr(
        api_gui.sauvegarde, "copier_si_configure", lambda *_a, **_k: ""
    )
    try:
        assert sauvegarde.demander_copie(source, destination, "2026-12-14")
        sauvegarde.attendre_copies()
    finally:
        sauvegarde.definir_notificateur_copie(None)

    assert vus and vus[0][0] == "copieSauvegarde"


def test_fermer_attend_les_copies(
    api: api_gui.Api, monkeypatch: pytest.MonkeyPatch
) -> None:
    vus: list[bool] = []
    monkeypatch.setattr(
        api_gui.sauvegarde, "attendre_copies", lambda: vus.append(True) or []
    )

    api.fermer()

    assert vus == [True]


def test_fermer_laisse_finir_une_copie_sans_page(
    api: api_gui.Api,
    chemins: Chemins,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = tmp_path / ".copie-2026-12-14"
    source.mkdir()
    (source / "facture.pdf").write_bytes(b"%PDF")
    destination = replace(chemins, copie_sauvegardes=tmp_path / "copie")
    commence = threading.Event()
    fini = threading.Event()

    def copie_lente(
        _source: Path,
        _chemins: Chemins,
        nom_copie: str = "",
        racine: Path | None = None,
    ) -> str:
        commence.set()
        assert fini.wait(10.0)
        return ""

    monkeypatch.setattr(api_gui.sauvegarde, "copier_si_configure", copie_lente)
    api._page_prete = True
    assert sauvegarde.demander_copie(source, destination, "2026-12-14")
    termine = threading.Event()

    def fermer() -> None:
        api.fermer()
        termine.set()

    fil = threading.Thread(target=fermer)
    fil.start()
    try:
        assert commence.wait(5.0)
        assert not termine.is_set()
    finally:
        fini.set()
    assert termine.wait(5.0)
    assert not source.exists()


def test_enregistrer_copie_cle_refuse_une_autre_cle(
    api: api_gui.Api, tmp_path: Path
) -> None:
    source = tmp_path / "secret.txt"
    source.write_text("x", encoding="utf-8")
    chiffrement_sauvegarde.chiffrer(source, tmp_path / "secret.enc")
    dossier = tmp_path / "cle-copie"
    dossier.mkdir()
    api._fenetre = FenetreFactice([str(dossier)])
    premier = api.enregistrer_copie_cle()
    assert premier["ok"] is True
    fichier = Path(premier["chemin"])
    ancienne = fichier.read_bytes()
    chiffrement_sauvegarde.CLE.write_bytes(b"x" * 32)

    second = api.enregistrer_copie_cle()

    assert second["ok"] is False
    assert "différente" in second["message"]
    assert fichier.read_bytes() == ancienne


def test_enregistrer_copie_cle_annule(api: api_gui.Api) -> None:
    api._fenetre = FenetreFactice([])

    resultat = api.enregistrer_copie_cle()

    assert resultat["annule"] is True
    assert resultat["message"] == ""


def test_sauvegarde_hebdomadaire_a_l_ouverture(
    api: api_gui.Api,
    chemins: Chemins,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    sauvegardes = tmp_path / "sauvegardes"
    monkeypatch.setattr(api_gui.sauvegarde, "SAUVEGARDES_DIR", sauvegardes)
    monkeypatch.setattr(api_gui.sauvegarde, "CONFIG_DIR", tmp_path / "config")
    BaseFactures(chemins.base_db)

    premiere = api.sauvegarde_a_l_ouverture()
    assert premiere["ok"] is True
    assert premiere["creee"] is True
    dossier = Path(str(premiere["dossier"]))
    assert dossier.parent == sauvegardes
    assert (dossier / "MANIFESTE.json").is_file()

    # Une deuxieme ouverture dans la meme semaine ne refait rien.
    seconde = api.sauvegarde_a_l_ouverture()
    assert seconde == {"ok": True, "creee": False, "message": ""}
    assert len(list(sauvegardes.iterdir())) == 1


def test_sauvegarde_hebdomadaire_pendant_que_l_application_reste_ouverte(
    api: api_gui.Api,
    chemins: Chemins,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    sauvegardes = tmp_path / "sauvegardes"
    monkeypatch.setattr(api_gui.sauvegarde, "SAUVEGARDES_DIR", sauvegardes)
    monkeypatch.setattr(api_gui.sauvegarde, "CONFIG_DIR", tmp_path / "config")
    BaseFactures(chemins.base_db)
    # Une sauvegarde vieille de huit jours est due.
    ancienne = sauvegardes / (date.today() - timedelta(days=8)).isoformat()
    ancienne.mkdir(parents=True)

    resultat = api.sauvegarde_hebdomadaire()
    assert resultat["ok"] is True
    assert resultat["creee"] is True
    assert Path(str(resultat["dossier"])).name == date.today().isoformat()

    # Une deuxieme verification le meme jour ne refait rien.
    assert api.sauvegarde_hebdomadaire() == {
        "ok": True,
        "creee": False,
        "message": "",
    }


def test_le_minuteur_cree_la_sauvegarde_due(
    api: api_gui.Api,
    chemins: Chemins,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    sauvegardes = tmp_path / "sauvegardes"
    monkeypatch.setattr(api_gui.sauvegarde, "SAUVEGARDES_DIR", sauvegardes)
    monkeypatch.setattr(api_gui.sauvegarde, "CONFIG_DIR", tmp_path / "config")
    BaseFactures(chemins.base_db)
    ancienne = sauvegardes / (date.today() - timedelta(days=8)).isoformat()
    ancienne.mkdir(parents=True)

    fini = threading.Event()
    sauvegarde_reelle = api.sauvegarde_hebdomadaire

    def action() -> dict:
        resultat = sauvegarde_reelle()
        if resultat.get("creee"):
            fini.set()
        return resultat

    surveillance = app_gui.SurveillanceSauvegarde(action, intervalle=0.01)
    surveillance.demarrer()
    try:
        assert fini.wait(5.0)
    finally:
        surveillance.arreter()
    assert (sauvegardes / date.today().isoformat()).is_dir()


def test_sauvegarde_hebdomadaire_pendant_un_traitement(
    api: api_gui.Api, chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    BaseFactures(chemins.base_db)

    def verrou_occupe(*_args: object, **_kwargs: object) -> None:
        raise api_gui.VerrouOccupe("Un autre traitement est déjà en cours.")

    monkeypatch.setattr(api_gui, "Verrou", verrou_occupe)
    resultat = api.sauvegarde_hebdomadaire()
    assert resultat["ok"] is False
    assert "retentée" in resultat["message"]
    assert "Relancez" not in resultat["message"]


def test_sauvegarde_a_l_ouverture_sans_base(
    api: api_gui.Api, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    sauvegardes = tmp_path / "sauvegardes"
    monkeypatch.setattr(api_gui.sauvegarde, "SAUVEGARDES_DIR", sauvegardes)
    resultat = api.sauvegarde_a_l_ouverture()
    assert resultat == {"ok": True, "creee": False, "message": ""}
    assert not sauvegardes.exists()


def test_sauvegarde_a_l_ouverture_en_echec(
    api: api_gui.Api, chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    BaseFactures(chemins.base_db)
    monkeypatch.setattr(api_gui.sauvegarde, "si_besoin", lambda *_args, **_kwargs: None)
    monkeypatch.setattr(
        api_gui.sauvegarde,
        "dernier_echec",
        "La sauvegarde automatique n'a pas pu être créée.",
    )
    resultat = api.sauvegarde_a_l_ouverture()
    assert resultat["ok"] is False
    assert resultat["creee"] is False
    assert "pas pu" in resultat["message"]


def test_sauvegarde_a_l_ouverture_pendant_un_traitement(
    api: api_gui.Api, chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    BaseFactures(chemins.base_db)

    def verrou_occupe(*_args: object, **_kwargs: object) -> None:
        raise api_gui.VerrouOccupe("Un autre traitement est déjà en cours.")

    monkeypatch.setattr(api_gui, "Verrou", verrou_occupe)
    resultat = api.sauvegarde_a_l_ouverture()
    assert resultat["ok"] is False
    assert "autre traitement" in resultat["message"]


def test_sauvegarde_a_l_ouverture_sur_une_panne(
    api: api_gui.Api, chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    BaseFactures(chemins.base_db)

    def panne(_chemins: Chemins, *_args: object, **_kwargs: object) -> None:
        raise RuntimeError("chiffrement")

    monkeypatch.setattr(api_gui.sauvegarde, "si_besoin", panne)
    resultat = api.sauvegarde_a_l_ouverture()
    assert resultat["ok"] is False
    assert resultat["creee"] is False
    assert "n'a pas pu" in resultat["message"]


def test_sauvegarde_a_l_ouverture_refusee(
    api: api_gui.Api, monkeypatch: pytest.MonkeyPatch
) -> None:
    def refus(_chemins: Chemins) -> None:
        raise api_gui.securite_chemins.CheminDangereux("Dossier refusé.")

    monkeypatch.setattr(api_gui.securite_chemins, "verifier_chemins_travail", refus)
    resultat = api.sauvegarde_a_l_ouverture()
    assert resultat["ok"] is False
    assert "dossiers de l'application" in resultat["message"]


def test_verifier_archives_periodique(
    api: api_gui.Api,
    chemins: Chemins,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    assert api.verifier_archives_periodique() == {
        "ok": True,
        "execute": False,
        "avertissements": [],
    }
    base = BaseFactures(chemins.base_db)
    identifiant = base.enregistrer(facture, "a" * 64, "Factur-X", "facture.pdf")
    base.definir_archive(identifiant, str(chemins.archives / "absent.pdf"))

    resultat = api.verifier_archives_periodique()
    assert resultat["execute"] is True
    assert resultat["ok"] is False
    assert any("introuvable" in a for a in resultat["avertissements"])

    resultat = api.verifier_archives_periodique()
    assert resultat["execute"] is False
    assert any("introuvable" in a for a in resultat["avertissements"])

    def panne(*_args: object, **_kwargs: object) -> None:
        raise RuntimeError("panne")

    monkeypatch.setattr(api_gui.verification_pdf, "controler_periodiquement", panne)
    assert api.verifier_archives_periodique() == {
        "ok": False,
        "execute": False,
        "avertissements": ["Le contrôle des PDF archivés n'a pas pu être terminé."],
    }

    def verrou_occupe(*_args: object, **_kwargs: object) -> None:
        raise api_gui.VerrouOccupe("en cours")

    monkeypatch.setattr(api_gui, "Verrou", verrou_occupe)
    assert api.verifier_archives_periodique() == {
        "ok": False,
        "execute": False,
        "avertissements": [],
    }

    def refus(_chemins: Chemins) -> None:
        raise api_gui.securite_chemins.CheminDangereux("refusé")

    monkeypatch.setattr(api_gui.securite_chemins, "verifier_chemins_travail", refus)
    assert api.verifier_archives_periodique()["ok"] is False


def test_restauration_dans_un_dossier_temporaire(
    api: api_gui.Api,
    chemins: Chemins,
    facture: FactureExtraite,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    config = tmp_path / "config"
    config.mkdir()
    (config / "fournisseurs.json").write_text("{}", encoding="utf-8")
    monkeypatch.setattr(api_gui.sauvegarde, "CONFIG_DIR", config)
    BaseFactures(chemins.base_db).enregistrer(
        facture, "f" * 64, "test", "facture.pdf"
    )
    pdf = chemins.archives / "BIHR" / "facture.pdf"
    pdf.parent.mkdir(parents=True, exist_ok=True)
    pdf.write_bytes(b"%PDF-1.4 active")
    dossier, _copies = api_gui.sauvegarde.creer(chemins, tmp_path / "sauvegardes")
    assert dossier is not None
    monkeypatch.setattr(api_gui, "SAUVEGARDES_DIR", tmp_path / "sauvegardes")

    liste = api.lister_sauvegardes()
    assert liste["ok"] is True
    assert liste["sauvegardes"][0]["chemin"] == str(dossier.resolve())

    api._fenetre = FenetreFactice([str(dossier)])
    choix = api.choisir_sauvegarde()
    assert choix["ok"] is True
    assert choix["chemin"] == str(dossier.resolve())

    verification = api.verifier_restauration(str(dossier))
    assert verification["ok"] is True
    assert verification["chiffree"] is True
    assert verification["manifeste_verifie"] is True
    assert verification["cle_verifiee"] is True
    assert "Clé de déchiffrement vérifiée" in verification["message"]
    assert verification["fichiers"] >= 2
    assert api.verifier_restauration(str(tmp_path / "absente"))["ok"] is False

    invalide = tmp_path / "invalide"
    invalide.mkdir()
    (invalide / "MANIFESTE.json").write_text("{}", encoding="utf-8")
    refus_invalide = api.verifier_restauration(str(invalide))
    assert refus_invalide["ok"] is False
    assert "manifeste" in refus_invalide["message"].lower()
    assert "Errno" not in refus_invalide["message"]
    assert "No such file" not in refus_invalide["message"]
    assert refus_invalide["manifeste_verifie"] is False
    assert refus_invalide["cle_verifiee"] is False

    vide = tmp_path / "vide"
    vide.mkdir()
    (vide / "MANIFESTE.json").write_text('{"fichiers": []}', encoding="utf-8")
    refus_vide = api.verifier_restauration(str(vide))
    assert refus_vide["ok"] is False
    assert "manifeste" in refus_vide["message"].lower()
    assert "Errno" not in refus_vide["message"]

    sans_manifeste = tmp_path / "sans_manifeste"
    sans_manifeste.mkdir()
    (sans_manifeste / "factures.db").write_text("ancienne base", encoding="utf-8")
    refus = api.verifier_restauration(str(sans_manifeste))
    assert refus["ok"] is False
    assert "manifeste" in refus["message"].lower()
    assert "introuvable" in refus["message"].lower()
    assert "Errno" not in refus["message"]
    assert "No such file" not in refus["message"]
    assert refus["manifeste_verifie"] is False
    assert refus["cle_verifiee"] is False
    assert api.restaurer_sauvegarde(str(sans_manifeste), "RESTAURER")["ok"] is False

    assert api.restaurer_sauvegarde(str(dossier), "NON")["ok"] is False
    avant_base = chemins.base_db.read_bytes()
    avant_pdf = pdf.read_bytes()
    resultat = api.restaurer_sauvegarde(str(dossier), "RESTAURER")
    assert resultat["ok"] is True
    destination = Path(resultat["destination"])
    try:
        assert destination.is_dir()
        assert (destination / "data" / "factures.db").is_file()
        assert (
            destination / "archives_fournisseurs" / "BIHR" / "facture.pdf"
        ).read_bytes() == avant_pdf
        assert chemins.base_db.read_bytes() == avant_base
        assert pdf.read_bytes() == avant_pdf
        monkeypatch.setattr(api, "_ouvrir", lambda _chemin: True)
        assert api.ouvrir_restauration() is True

        monkeypatch.setenv(
            "FACTURE_AUTO_BACKUP_KEY",
            base64.b64encode(b"z" * 32).decode("ascii"),
        )
        refus = api.verifier_restauration(str(dossier))
        assert refus["ok"] is False
        assert "clé" in refus["message"].lower()
        assert api.restaurer_sauvegarde(str(dossier), "RESTAURER")["ok"] is False
        assert chemins.base_db.read_bytes() == avant_base
        assert pdf.read_bytes() == avant_pdf
    finally:
        monkeypatch.delenv("FACTURE_AUTO_BACKUP_KEY", raising=False)
        shutil.rmtree(destination, ignore_errors=True)


class FenetreEnErreur:
    def evaluate_js(self, _script: str) -> None:
        raise RuntimeError("page fermee")

    def create_file_dialog(self, *_args: object, **_kwargs: object) -> list[str]:
        raise RuntimeError("dialogue ferme")


def test_init_attacher_pousser(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    instance = api_gui.Api()
    fenetre = FenetreFactice()
    instance.attacher(fenetre)
    instance._pousser("test", {"a": 1})
    assert "window.test" in fenetre.scripts[0]
    instance._fenetre = FenetreEnErreur()
    instance._pousser("test", {"a": 1})
    assert api._compter_pdf(Path(__file__)) == 0


def test_ouvrir_et_cibles(api: api_gui.Api, chemins: Chemins, monkeypatch: pytest.MonkeyPatch) -> None:
    assert api._cible_ouverture("a_verifier") == chemins.a_verifier
    assert api._cible_ouverture("dossier_entree") == chemins.entree
    api.reglages.definir("fichier_suivi_excel", str(chemins.entree.parent / "absent.xlsx"))
    assert api._cible_ouverture("fichier_suivi_excel") == chemins.entree.parent
    monkeypatch.setattr(api_gui.subprocess, "Popen", lambda *_a, **_k: None)
    monkeypatch.setattr(api_gui.sys, "platform", "linux")
    assert api._ouvrir(chemins.entree) is True
    assert api.ouvrir_element("a_verifier") is True


def test_arreter_tri(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    assert api.arreter_tri()["arret"] is False

    class FauxThread:
        def __init__(self, **_kwargs: object) -> None:
            pass

        def start(self) -> None:
            pass

    monkeypatch.setattr(api_gui.threading, "Thread", FauxThread)
    assert api.lancer_tri()["demarre"] is True
    reponse = api.arreter_tri()
    assert reponse["arret"] is True
    assert api._arret is not None and api._arret.is_set()


def test_tri_erreur_interruption_transmet_une_alerte_visible(
    api: api_gui.Api, monkeypatch: pytest.MonkeyPatch
) -> None:
    pousses: list[tuple[str, dict[str, object]]] = []
    monkeypatch.setattr(
        api, "_pousser", lambda fonction, charge: pousses.append((fonction, charge))
    )

    def coupe(**_options: object) -> api_gui.pipeline.Bilan:
        raise KeyboardInterrupt

    monkeypatch.setattr(api_gui.pipeline, "executer", coupe)

    api._executer_tri(False)

    assert len(pousses) == 1
    fonction, charge = pousses[0]
    assert fonction == "triErreur"
    assert "interrompu" in str(charge["message"])
    assert charge["interruption"] is True
    assert api._en_cours is False


def test_executer_tri_transmet_l_evenement_d_arret(
    api: api_gui.Api, monkeypatch: pytest.MonkeyPatch
) -> None:
    arret = threading.Event()
    recu: dict[str, object] = {}

    def executer(**options: object) -> api_gui.pipeline.Bilan:
        recu.update(options)
        return api_gui.pipeline.Bilan()

    monkeypatch.setattr(api_gui.pipeline, "executer", executer)
    monkeypatch.setattr(api, "exporter_numbers", lambda: {"ok": True})
    monkeypatch.setattr(api, "_pousser", lambda _fonction, _charge: None)

    api._executer_tri(False, arret)

    assert recu["arret"] is arret


def test_lancer_tri_et_busy(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    class FauxThread:
        def __init__(self, **_kwargs: object) -> None:
            pass

        def start(self) -> None:
            pass

    monkeypatch.setattr(api_gui.threading, "Thread", FauxThread)
    assert api.lancer_tri()["demarre"] is True
    api._en_cours = True
    assert api.lancer_tri()["demarre"] is False
    assert api.reinitialiser_donnees()["ok"] is False


def test_erreurs_api(api: api_gui.Api, chemins: Chemins, monkeypatch: pytest.MonkeyPatch) -> None:
    def refuser() -> Chemins:
        raise api_gui.securite_chemins.CheminDangereux("refuse")

    monkeypatch.setattr(api, "_chemins_surs", refuser)
    assert api.rechercher_factures()["ok"] is False
    assert api.reessayer_a_verifier()["deplaces"] == 0
    assert api.exporter_numbers()["ok"] is False
    api._fenetre = FenetreFactice(["x"])
    assert api.importer_tableau()["ok"] is False


def test_importer_sans_choix(api: api_gui.Api) -> None:
    api._fenetre = FenetreFactice([])
    assert "reglages" in api.importer_tableau()


def test_gmail_et_outlook_erreurs(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(api_gui.gmail_fetcher, "verifier_connexion", lambda _a, _m: (False, "refus"))
    assert api.connecter_gmail("a@b.fr", "secret")["ok"] is False
    api._outlook_en_cours = True
    assert api.connecter_outlook()["demarre"] is False
    api._outlook_en_cours = False

    def panne(_identifiant: str) -> dict[str, object]:
        raise RuntimeError("panne")

    monkeypatch.setattr(api_gui.outlook_fetcher, "demander_code", panne)
    assert api.connecter_outlook()["demarre"] is False
    monkeypatch.setattr(api_gui.outlook_fetcher, "dossiers_surveilles", lambda: [])

    def panne_dossiers() -> list[dict[str, object]]:
        raise RuntimeError("panne")

    monkeypatch.setattr(api_gui.outlook_fetcher, "dossiers_disponibles", panne_dossiers)
    assert api.dossiers_outlook()["ok"] is False


def test_liens_erreurs(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    def panne(_url: str) -> bool:
        raise RuntimeError("navigateur")

    monkeypatch.setattr(api_gui.webbrowser, "open", panne)
    assert api.ouvrir_lien("https://example.com") is False
    assert api.ouvrir_portail_agiris() is False
    assert api.ouvrir_lien_outlook() is False


def test_sauvegarde_et_correction_en_echec(
    api: api_gui.Api, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(api_gui.sauvegarde, "creer", lambda _chemins: (None, 0))
    assert api.sauvegarder_maintenant()["ok"] is False
    monkeypatch.setattr(api_gui.corrections, "modifier", lambda *_a, **_k: (False, "refus"))
    assert api.corriger_facture(1, "A", "B", "2026-01-01", "10")["ok"] is False
    monkeypatch.setattr(api_gui.corrections, "annuler", lambda *_a, **_k: (False, "refus"))
    assert api.annuler_facture(1)["ok"] is False


def test_resume_tableaux_en_erreur(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    import src.database

    class BaseEnPanne:
        def __init__(self, *_args: object, **_kwargs: object) -> None:
            raise sqlite3.OperationalError("base illisible")

    monkeypatch.setattr(src.database, "BaseFactures", BaseEnPanne)
    assert api.resume_tableaux()["nombre"] == 0


def test_choix_et_ouverture_en_erreur(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    api._fenetre = None
    assert "reglages" in api.choisir_dossier("inconnu")
    assert "reglages" in api.choisir_fichier("inconnu")
    api._fenetre = FenetreEnErreur()
    assert "reglages" in api.choisir_dossier("dossier_entree")
    assert "reglages" in api.choisir_fichier("fichier_suivi_excel")
    assert "reglages" in api.ajouter_fichiers()

    def refuser() -> Chemins:
        raise api_gui.securite_chemins.CheminDangereux("refuse")

    monkeypatch.setattr(api, "_chemins_surs", refuser)
    assert api.ouvrir_a_verifier() is False
    assert api.ouvrir_element("dossier_entree") is False
    assert api._copier([])["ajoutes"] == 0


def test_divers_et_reglages(api: api_gui.Api, chemins: Chemins) -> None:
    assert api.rafraichir()["reglages"]
    assert api.ajouter_chemins([])["ajoutes"] == 0
    assert api.definir_tri_tva("total")["tri_tva"] == "total"
    assert api.definir_recherche_depuis("2024-01")["reglages"]["recherche_depuis"] == "2024-01"
    assert api.reessayer_a_verifier()["deplaces"] == 0
    api._en_cours = True
    assert api.reessayer_a_verifier()["deplaces"] == 0
    api._en_cours = False
    assert api._cible_ouverture("sauvegardes").name
    assert api.compter_fichiers() >= 0


def test_importer_variantes(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    api._fenetre = FenetreFactice(["tableau.xlsx"])
    monkeypatch.setattr(api_gui.import_excel, "importer", lambda *_a, **_k: {"ajoutees": 0})
    assert api.importer_tableau()["ok"] is True

    monkeypatch.setattr(api_gui.import_excel, "importer", lambda *_a, **_k: {"ajoutees": 1})
    monkeypatch.setattr(api_gui.excel_manager, "synchroniser", lambda *_a, **_k: (_ for _ in ()).throw(OSError("Excel")))
    resultat = api.importer_tableau()
    assert resultat["import"]["avertissement"]

    monkeypatch.setattr(api_gui.import_excel, "importer", lambda *_a, **_k: (_ for _ in ()).throw(RuntimeError("imp")))
    assert api.importer_tableau()["ok"] is False

    class VerrouOccupe:
        def __init__(self, *_args: object, **_kwargs: object) -> None:
            raise api_gui.VerrouOccupe("occupe")

    monkeypatch.setattr(api_gui, "Verrou", VerrouOccupe)
    assert api.importer_tableau()["ok"] is False


def test_rechercher_erreurs(api: api_gui.Api, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(api.reglages, "boite_active", lambda _nom: True)
    monkeypatch.setattr(api_gui.gmail_fetcher, "recuperer_factures", lambda *_a, **_k: [])
    monkeypatch.setattr(api_gui.outlook_fetcher, "recuperer_factures", lambda *_a, **_k: [])
    assert api.rechercher_factures()["ok"] is False
    monkeypatch.setattr(
        api_gui.gmail_fetcher,
        "recuperer_factures",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("gmail indisponible")),
    )
    resultat = api.rechercher_factures()
    assert resultat["ok"] is False
    assert resultat["erreur"] is True
    assert "Gmail : gmail indisponible" in resultat["message"]

    # Outlook a récupéré une facture : le succès partiel ne doit pas masquer
    # la panne Gmail.
    monkeypatch.setattr(
        api_gui.outlook_fetcher, "recuperer_factures", lambda *_a, **_k: [Path("ok.pdf")]
    )
    resultat = api.rechercher_factures()
    assert resultat["ok"] is True
    assert resultat["erreur"] is True
    assert "1 nouvelle(s) facture(s)" in resultat["message"]
    assert "Gmail : gmail indisponible" in resultat["message"]

    def refuser() -> Chemins:
        raise api_gui.securite_chemins.CheminDangereux("refuse")

    monkeypatch.setattr(api, "_chemins_surs", refuser)
    assert api.lancer_tri()["demarre"] is False
    assert api.rechercher_factures()["ok"] is False


def test_factures_et_pdf(
    api: api_gui.Api, chemins: Chemins, facture: FactureExtraite, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    identifiant = base.enregistrer(facture, "e" * 64, "test", "f.pdf")
    archive = chemins.archives / "ACME" / "f.pdf"
    archive.parent.mkdir(parents=True, exist_ok=True)
    archive.write_bytes(b"%PDF")
    base.definir_archive(identifiant, str(archive))
    assert api._chemin_facture("") is None
    assert api._chemin_facture("../../hors.pdf") is None
    assert api._chemin_facture(str(archive)) == archive.resolve()
    monkeypatch.setattr(api, "_ouvrir", lambda _chemin: True)
    assert api.ouvrir_facture(identifiant)["ok"] is True
    assert api.ouvrir_paire(identifiant, 999)["ok"] is True
    assert api.rechercher_dans_mes_factures("introuvable")["resultats"] == []


def _entree_mail_ignore(
    fournisseur: str,
    identifiant: str,
    *,
    date: str,
    boite: str,
    objet: str,
    pieces: list[str],
) -> str:
    cle = mails_ignores.cle_mail(fournisseur, identifiant)
    module = api_gui.gmail_fetcher if fournisseur == "gmail" else api_gui.outlook_fetcher
    mails_ignores.ajouter(
        module.chemin_mails_ignores(),
        {
            "cle": cle,
            "fournisseur": fournisseur,
            "message_id": identifiant,
            "uid": "7",
            "boite": boite,
            "objet": objet,
            "expediteur": f"Expéditeur <{fournisseur}@example.com>",
            "date": date,
            "pieces": pieces,
            "raison": "Test",
        },
    )
    return cle


def test_mails_ignores_liste_tri_et_recuperation_manuelle(
    api: api_gui.Api, chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    gmail = api_gui.gmail_fetcher
    outlook = api_gui.outlook_fetcher
    cle_gmail = _entree_mail_ignore(
        "gmail",
        "<g@example.com>",
        date="2026-11-01",
        boite="Gmail",
        objet="Votre commande",
        pieces=["recu.pdf"],
    )
    cle_outlook = _entree_mail_ignore(
        "outlook",
        "om1",
        date="2026-11-05",
        boite="Outlook",
        objet="Renouvellement",
        pieces=["a.pdf", "b.pdf"],
    )

    etat = api.etat_initial()
    assert etat["mails_ignores"] == 2
    liste = api.lister_mails_ignores()
    assert liste["ok"] is True
    assert liste["total"] == 2
    assert [mail["cle"] for mail in liste["mails"]] == [cle_outlook, cle_gmail]
    assert all("message_id" not in mail for mail in liste["mails"])

    appels: list[tuple[str, object, Path]] = []

    def recuperer_gmail(cle: str, dossier: Path) -> list[Path]:
        appels.append(("gmail", cle, dossier))
        fichier = Path(dossier) / "recu.pdf"
        fichier.write_bytes(b"%PDF recu")
        mails_ignores.retirer(gmail.chemin_mails_ignores(), cle)
        return [fichier]

    monkeypatch.setattr(gmail, "recuperer_mail_ignore", recuperer_gmail)
    resultat = api.recuperer_mail_ignore(cle_gmail)
    assert resultat["ok"] is True
    assert resultat["recuperes"] == 1
    assert resultat["message"] == (
        "PDF récupéré : recu.pdf. Vous pouvez lancer le tri."
    )
    assert [mail["cle"] for mail in resultat["mails"]] == [cle_outlook]
    assert resultat["etat"]["fichiers"] == 1
    assert resultat["etat"]["mails_ignores"] == 1
    assert appels == [("gmail", cle_gmail, chemins.entree)]

    def panne_outlook(_cle: str, _dossier: Path) -> list[Path]:
        raise RuntimeError("Microsoft a refusé l'accès au courrier.")

    monkeypatch.setattr(outlook, "recuperer_mail_ignore", panne_outlook)
    erreur = api.recuperer_mail_ignore(cle_outlook)
    assert erreur["ok"] is False
    assert erreur["message"] == "Microsoft a refusé l'accès au courrier."
    assert erreur["etat"]["mails_ignores"] == 1
    assert [mail["cle"] for mail in erreur["mails"]] == [cle_outlook]
    assert len(api.lister_mails_ignores()["mails"]) == 1

    def recuperer_outlook(cle: str, dossier: Path) -> list[Path]:
        appels.append(("outlook", cle, dossier))
        fichiers = [Path(dossier) / "a.pdf", Path(dossier) / "b.pdf"]
        for index, fichier in enumerate(fichiers):
            fichier.write_bytes(b"%PDF " + str(index).encode("ascii"))
        mails_ignores.retirer(outlook.chemin_mails_ignores(), cle)
        return fichiers

    monkeypatch.setattr(outlook, "recuperer_mail_ignore", recuperer_outlook)
    resultat = api.recuperer_mail_ignore(cle_outlook)
    assert resultat["ok"] is True
    assert resultat["recuperes"] == 2
    assert "2 PDF récupérés : a.pdf, b.pdf" in resultat["message"]
    assert resultat["mails"] == []
    assert resultat["etat"]["fichiers"] == 3
    assert resultat["etat"]["mails_ignores"] == 0
    assert appels[-1] == ("outlook", cle_outlook, chemins.entree)

    assert api.recuperer_mail_ignore("")["ok"] is False
    inconnue = api.recuperer_mail_ignore("inconnue")
    assert inconnue["ok"] is False
    assert "plus dans la liste" in inconnue["message"]

    # Un PDF vide ne doit pas être annoncé comme récupéré.
    cle_vide = _entree_mail_ignore(
        "gmail",
        "<vide@example.com>",
        date="2026-11-02",
        boite="Gmail",
        objet="Vide",
        pieces=["vide.pdf"],
    )
    monkeypatch.setattr(gmail, "recuperer_mail_ignore", lambda *_a, **_k: [])
    vide = api.recuperer_mail_ignore(cle_vide)
    assert vide["ok"] is False
    assert "Aucun PDF" in vide["message"]


def test_retirer_mail_ignore_api(
    api: api_gui.Api, monkeypatch: pytest.MonkeyPatch
) -> None:
    cle = _entree_mail_ignore(
        "gmail",
        "<retirer@example.com>",
        date="2026-11-04",
        boite="Gmail",
        objet="À retirer",
        pieces=["recu.pdf"],
    )
    assert api.etat_initial()["mails_ignores"] == 1

    resultat = api.retirer_mail_ignore(cle)
    assert resultat["ok"] is True
    assert resultat["message"] == (
        "Mail retiré de la liste. Aucun mail n'a été modifié dans la boîte."
    )
    assert resultat["mails"] == []
    assert resultat["etat"]["mails_ignores"] == 0
    assert api.lister_mails_ignores()["mails"] == []

    inconnu = api.retirer_mail_ignore(cle)
    assert inconnu["ok"] is False
    assert "plus dans la liste" in inconnu["message"]
    assert api.retirer_mail_ignore("")["ok"] is False

    cle_outlook = _entree_mail_ignore(
        "outlook",
        "om-a-retirer",
        date="2026-11-05",
        boite="Outlook",
        objet="À retirer aussi",
        pieces=["recu.pdf"],
    )
    monkeypatch.setattr(api_gui.mails_ignores, "retirer", lambda *_a, **_k: False)
    echec = api.retirer_mail_ignore(cle_outlook)
    assert echec["ok"] is False
    assert "n'a pas pu être retiré" in echec["message"]
    assert echec["etat"]["mails_ignores"] == 1
    assert len(echec["mails"]) == 1


def test_mails_ignores_api_refus_et_verrou(
    api: api_gui.Api, chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins_surs = api._chemins_surs

    def refuser() -> Chemins:
        raise api_gui.securite_chemins.CheminDangereux("refuse")

    monkeypatch.setattr(api, "_chemins_surs", refuser)
    assert api.lister_mails_ignores() == {
        "ok": False,
        "message": "refuse",
        "mails": [],
        "total": 0,
    }
    resultat = api.recuperer_mail_ignore("x")
    assert resultat["ok"] is False
    assert resultat["message"] == "refuse"
    assert "etat" in resultat
    assert api.retirer_mail_ignore("x")["ok"] is False

    monkeypatch.setattr(api, "_chemins_surs", chemins_surs)
    cle = _entree_mail_ignore(
        "gmail",
        "<verrou@example.com>",
        date="2026-11-03",
        boite="Gmail",
        objet="Verrou",
        pieces=["x.pdf"],
    )

    class VerrouOccupe:
        def __init__(self, *_args: object, **_kwargs: object) -> None:
            raise api_gui.VerrouOccupe("Une opération est déjà en cours.")

    monkeypatch.setattr(api_gui, "Verrou", VerrouOccupe)
    resultat = api.recuperer_mail_ignore(cle)
    assert resultat["ok"] is False
    assert resultat["message"] == "Une opération est déjà en cours."
    assert resultat["etat"]["mails_ignores"] == 1
    assert api.retirer_mail_ignore(cle)["ok"] is False


def test_rechercher_factures_signale_les_mails_ignores(
    api: api_gui.Api, monkeypatch: pytest.MonkeyPatch
) -> None:
    _entree_mail_ignore(
        "gmail",
        "<g@example.com>",
        date="2026-11-01",
        boite="Gmail",
        objet="Votre commande",
        pieces=["recu.pdf"],
    )
    monkeypatch.setattr(api.reglages, "boite_active", lambda _nom: _nom == "gmail")
    monkeypatch.setattr(api_gui.gmail_fetcher, "recuperer_factures", lambda *_a, **_k: [])
    resultat = api.rechercher_factures()
    assert resultat["ok"] is False
    assert resultat["mails_ignores"] == 1
    assert "1 mail avec un PDF non retenu est à récupérer à la main" in resultat["message"]
    assert "Mails avec un PDF non retenu" in resultat["message"]

    _entree_mail_ignore(
        "outlook",
        "om2",
        date="2026-11-02",
        boite="Outlook",
        objet="Assurance",
        pieces=["attestation.pdf"],
    )
    monkeypatch.setattr(api.reglages, "boite_active", lambda _nom: True)
    monkeypatch.setattr(api_gui.outlook_fetcher, "recuperer_factures", lambda *_a, **_k: [])
    resultat = api.rechercher_factures()
    assert resultat["mails_ignores"] == 2
    assert "2 mails avec un PDF non retenu sont à récupérer à la main" in resultat["message"]
    assert resultat["etat"]["mails_ignores"] == 2


def test_etat_chemin_dangereux(api: api_gui.Api) -> None:
    api.reglages.chemins = lambda: Chemins(  # type: ignore[method-assign]
        entree=Path.home(),
        archives=Path.home(),
        suivi_xlsx=Path.home() / "suivi.xlsx",
        tva_xlsx=Path.home() / "tva.xlsx",
        base_db=Path.home() / "factures.db",
        a_verifier=Path.home() / "verifier",
        doublons=Path.home() / "doublons",
        ecartes=Path.home() / "ecartes",
        comptable=Path.home() / "comptable",
    )
    etat = api._etat()
    assert etat["fichiers"] == 0
    assert etat["message"]
