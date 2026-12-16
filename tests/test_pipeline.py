"""Tests du pipeline métier, sans réseau ni fenêtre graphique."""

from __future__ import annotations

import json
import logging
import shutil
import threading
import time
import zipfile
from dataclasses import replace
from datetime import date
from pathlib import Path

import pytest
from pypdf import PdfWriter

from src import pipeline, verification_pdf
from src.config import Chemins
from src.database import BaseFactures
from src.extractor import FactureExtraite, LigneTVA
from src.fichiers import nom_archive


def _xml_facturx(
    fournisseur: str = "ACME SARL",
    numero: str = "F-2026-001",
    date_facture: str = "2026-01-15",
    ht: float = 100.0,
    tva: float = 20.0,
    ttc: float = 120.0,
) -> str:
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<rsm:CrossIndustryInvoice xmlns:rsm="urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100"
 xmlns:ram="urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100"
 xmlns:udt="urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100">
 <rsm:ExchangedDocument><ram:ID>{numero}</ram:ID><ram:TypeCode>380</ram:TypeCode>
  <ram:IssueDateTime><udt:DateTimeString format="102">{date_facture.replace("-", "")}</udt:DateTimeString></ram:IssueDateTime>
 </rsm:ExchangedDocument>
 <rsm:SupplyChainTradeTransaction>
  <ram:ApplicableHeaderTradeAgreement><ram:SellerTradeParty><ram:Name>{fournisseur}</ram:Name></ram:SellerTradeParty></ram:ApplicableHeaderTradeAgreement>
  <ram:ApplicableHeaderTradeSettlement>
   <ram:ApplicableTradeTax><ram:BasisAmount>{ht:.2f}</ram:BasisAmount><ram:RateApplicablePercent>20</ram:RateApplicablePercent><ram:CalculatedAmount>{tva:.2f}</ram:CalculatedAmount></ram:ApplicableTradeTax>
   <ram:SpecifiedTradeSettlementHeaderMonetarySummation><ram:TaxBasisTotalAmount>{ht:.2f}</ram:TaxBasisTotalAmount><ram:TaxTotalAmount>{tva:.2f}</ram:TaxTotalAmount><ram:GrandTotalAmount>{ttc:.2f}</ram:GrandTotalAmount></ram:SpecifiedTradeSettlementHeaderMonetarySummation>
  </ram:ApplicableHeaderTradeSettlement>
 </rsm:SupplyChainTradeTransaction>
</rsm:CrossIndustryInvoice>
"""


def _creer_pdf(chemin: Path) -> Path:
    chemin.parent.mkdir(parents=True, exist_ok=True)
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    redacteur.add_attachment("factur-x.xml", _xml_facturx().encode("utf-8"))
    with chemin.open("wb") as flux:
        redacteur.write(flux)
    return chemin


def test_executer_une_facture_facturx(chemins: Chemins) -> None:
    _creer_pdf(chemins.entree / "facture.pdf")
    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
    )
    assert bilan.erreurs == []
    assert len(bilan.archives) == 1
    assert BaseFactures(chemins.base_db).compter() == 1
    assert (chemins.suivi_xlsx).is_file()
    assert (chemins.tva_xlsx).is_file()
    assert (chemins.comptable / "ecritures_fec.txt").is_file()
    archives = list(chemins.archives.rglob("*.pdf"))
    assert len(archives) == 1
    assert archives[0].name == nom_archive("2026-01-15", "ACME", "F-2026-001")


def test_executer_arret_cooperatif_apres_une_facture(chemins: Chemins) -> None:
    _creer_pdf(chemins.entree / "facture-1.pdf")
    _creer_pdf(chemins.entree / "facture-2.pdf")
    arret = threading.Event()

    def suivi(evenement: pipeline.Evenement) -> None:
        if evenement.nature == "facture":
            arret.set()

    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
        suivi=suivi,
        arret=arret,
    )

    assert bilan.arrete is True
    assert len(bilan.archives) == 1
    assert len(list(chemins.entree.glob("*.pdf"))) == 1
    assert any("Tri arrêté" in evenement.message for evenement in bilan.evenements)


def test_executer_arret_pendant_la_recherche_des_boites(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    arret = threading.Event()

    def recuperer_gmail(*_args: object, **_kwargs: object) -> None:
        arret.set()

    def refuser_si_appele(*_args: object, **_kwargs: object) -> None:
        raise AssertionError("La suite du tri ne doit pas démarrer après l'arrêt.")

    monkeypatch.setattr(pipeline, "etape_gmail", recuperer_gmail)
    monkeypatch.setattr(pipeline, "etape_outlook", refuser_si_appele)
    monkeypatch.setattr(pipeline, "etape_zip", refuser_si_appele)

    bilan = pipeline.executer(
        avec_gmail=True,
        avec_outlook=True,
        avec_ia=False,
        chemins=chemins,
        arret=arret,
    )

    assert bilan.arrete is True
    assert bilan.archives == []


def test_executer_signale_une_boite_illisible(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    def gmail_en_panne(
        _actif: bool,
        _chemins: Chemins,
        _depuis: str = "",
        erreurs: list[str] | None = None,
    ) -> int:
        if erreurs is not None:
            erreurs.append("Gmail : boîte indisponible")
        return 0

    monkeypatch.setattr(pipeline, "etape_gmail", gmail_en_panne)
    monkeypatch.setattr(pipeline, "etape_outlook", lambda *_a, **_k: 0)
    monkeypatch.setattr(pipeline, "etape_zip", lambda *_a, **_k: 0)

    bilan = pipeline.executer(
        avec_gmail=True,
        avec_outlook=True,
        avec_ia=False,
        chemins=chemins,
    )

    assert "Gmail : boîte indisponible" in bilan.avertissements
    assert any(
        evenement.nature == "erreur"
        and "Gmail : boîte indisponible" in evenement.message
        for evenement in bilan.evenements
    )


def test_executer_en_simulation_ne_touche_rien(chemins: Chemins) -> None:
    _creer_pdf(chemins.entree / "facture.pdf")
    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
        simulation=True,
    )
    assert len(bilan.archives) == 1
    assert (chemins.entree / "facture.pdf").is_file()
    assert BaseFactures(chemins.base_db).compter() == 0
    assert not chemins.base_db.with_name(verification_pdf.FICHIER_ETAT).exists()
    assert not chemins.base_db.with_name("rapports").exists()


def test_executer_ecrit_un_rapport_json_par_tri(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    _creer_pdf(chemins.entree / "facture.pdf")
    pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
    )
    dossier = chemins.base_db.with_name("rapports")
    fichiers = sorted(dossier.glob("execution_*.json"))
    assert [fichier.name for fichier in fichiers] == ["execution_0001.json"]
    premier = json.loads(fichiers[0].read_text(encoding="utf-8"))
    assert premier["numero_execution"] == 1
    assert premier["date"]
    assert premier["fichiers_lus"] == 1
    assert premier["acceptes"] == 1
    assert premier["doublons"] == 0
    assert premier["a_verifier"] == 0
    assert premier["totaux"] == {"ht": 100.0, "tva": 20.0, "ttc": 120.0}
    assert premier["avertissements"] == []
    assert premier["erreur"] == ""
    assert premier["fichiers"]["acceptes"]
    assert premier["fichiers"]["acceptes"][0].startswith("archives/")
    assert premier["fichiers"]["doublons"] == []
    assert premier["fichiers"]["a_verifier"] == []
    assert premier["arrete"] is False

    archive = next(chemins.archives.rglob("*.pdf"))
    (chemins.entree / "copie.pdf").write_bytes(archive.read_bytes())
    monkeypatch.setattr(
        pipeline.export_comptable,
        "preparer",
        lambda *_args, **_kwargs: {"avertissements": ["Avertissement de test."]},
    )
    pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
    )
    fichiers = sorted(dossier.glob("execution_*.json"))
    assert [fichier.name for fichier in fichiers] == [
        "execution_0001.json",
        "execution_0002.json",
    ]
    deuxieme = json.loads(fichiers[1].read_text(encoding="utf-8"))
    assert deuxieme["numero_execution"] == 2
    assert deuxieme["fichiers_lus"] == 1
    assert deuxieme["acceptes"] == 0
    assert deuxieme["doublons"] == 1
    assert deuxieme["a_verifier"] == 0
    assert deuxieme["totaux"] == {"ht": 0.0, "tva": 0.0, "ttc": 0.0}
    assert "Avertissement de test." in deuxieme["avertissements"]
    assert deuxieme["fichiers"]["acceptes"] == []
    assert deuxieme["fichiers"]["doublons"] == ["copie.pdf"]


def test_executer_arret_avant_traitement_ecrit_quand_meme_le_rapport(
    chemins: Chemins,
) -> None:
    _creer_pdf(chemins.entree / "facture.pdf")
    arret = threading.Event()
    arret.set()
    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
        arret=arret,
    )
    assert bilan.arrete is True
    fichiers = list(chemins.base_db.with_name("rapports").glob("execution_*.json"))
    assert len(fichiers) == 1
    rapport = json.loads(fichiers[0].read_text(encoding="utf-8"))
    assert rapport["fichiers_lus"] == 0
    assert rapport["arrete"] is True
    assert (chemins.entree / "facture.pdf").is_file()


def test_rapport_non_ecrit_signale_sans_casser_le_tri(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    def panne(*_args: object, **_kwargs: object) -> None:
        raise OSError("disque plein")

    monkeypatch.setattr(pipeline.rapports, "ecrire_rapport", panne)
    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
    )
    assert any(
        "rapport d'exécution" in avertissement
        for avertissement in bilan.avertissements
    )


def test_executer_ecrit_un_rapport_en_cas_d_erreur(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    def panne(**_kwargs: object) -> pipeline.Bilan:
        raise RuntimeError("boum")

    monkeypatch.setattr(pipeline, "_executer_sans_verrou", panne)

    with pytest.raises(RuntimeError, match="boum"):
        pipeline.executer(chemins=chemins)

    fichiers = list(chemins.base_db.with_name("rapports").glob("execution_*.json"))
    assert len(fichiers) == 1
    rapport = json.loads(fichiers[0].read_text(encoding="utf-8"))
    assert rapport["numero_execution"] == 1
    assert rapport["fichiers_lus"] == 0
    assert rapport["erreur"] == "RuntimeError: boum"
    assert rapport["fichiers"] == {
        "acceptes": [],
        "doublons": [],
        "a_verifier": [],
        "a_valider": [],
        "ecartes": [],
        "erreurs": [],
    }


def test_executer_verifie_les_archives_periodiquement(chemins: Chemins) -> None:
    _creer_pdf(chemins.entree / "facture.pdf")
    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
    )
    assert bilan.avertissements == []
    etat = chemins.base_db.with_name(verification_pdf.FICHIER_ETAT)
    assert etat.is_file()

    archive = next(chemins.archives.rglob("*.pdf"))
    donnees = archive.read_bytes()
    archive.write_bytes(donnees[: len(donnees) // 2])
    etat.unlink()
    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
    )
    assert any(
        "PDF non conforme" in avertissement
        for avertissement in bilan.avertissements
    )

    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
    )
    assert any(
        "PDF non conforme" in avertissement
        for avertissement in bilan.avertissements
    )


def test_controler_facture() -> None:
    valide = FactureExtraite(
        fournisseur_brut="ACME",
        numero_facture="F-1",
        date_facture="2026-01-15",
        montant_ht=100,
        montant_tva_total=20,
        montant_ttc=120,
        ventilation_tva=[LigneTVA(taux=20, base_ht=100, montant_tva=20)],
        est_un_avoir=False,
    )
    assert pipeline.controler_facture(valide) == []
    sans_ventilation = FactureExtraite(
        fournisseur_brut="ACME",
        numero_facture="F-2",
        date_facture="2026-01-15",
        montant_ht=100,
        montant_tva_total=20,
        montant_ttc=120,
        ventilation_tva=[],
        est_un_avoir=False,
    )
    assert any(
        "Ventilation TVA absente" in probleme
        for probleme in pipeline.controler_facture(sans_ventilation)
    )
    bases_fausses = FactureExtraite(
        fournisseur_brut="ACME",
        numero_facture="F-3",
        date_facture="2026-01-15",
        montant_ht=100,
        montant_tva_total=20,
        montant_ttc=120,
        ventilation_tva=[
            LigneTVA(taux=20, base_ht=40, montant_tva=10),
            LigneTVA(taux=20, base_ht=40, montant_tva=10),
        ],
        est_un_avoir=False,
    )
    problemes_bases = pipeline.controler_facture(bases_fausses)
    assert any("somme des bases" in probleme for probleme in problemes_bases)
    assert any("Ventilation TVA 1 incohérente" in probleme for probleme in problemes_bases)
    taux_sans_compte = FactureExtraite(
        fournisseur_brut="ACME",
        numero_facture="F-4",
        date_facture="2026-01-15",
        montant_ht=100,
        montant_tva_total=8.5,
        montant_ttc=108.5,
        ventilation_tva=[LigneTVA(taux=8.5, base_ht=100, montant_tva=8.5)],
        est_un_avoir=False,
    )
    assert any(
        "sans compte comptable" in probleme
        for probleme in pipeline.controler_facture(taux_sans_compte)
    )
    centime_sans_ventilation = FactureExtraite(
        fournisseur_brut="ACME",
        numero_facture="F-5",
        date_facture="2026-01-15",
        montant_ht=100,
        montant_tva_total=0.01,
        montant_ttc=100.01,
        ventilation_tva=[],
        est_un_avoir=False,
    )
    assert any(
        "Ventilation TVA absente" in probleme
        for probleme in pipeline.controler_facture(centime_sans_ventilation)
    )
    centime_faux = FactureExtraite(
        fournisseur_brut="ACME",
        numero_facture="F-6",
        date_facture="2026-01-15",
        montant_ht=100,
        montant_tva_total=0.01,
        montant_ttc=100.01,
        ventilation_tva=[LigneTVA(taux=20, base_ht=100, montant_tva=0.01)],
        est_un_avoir=False,
    )
    assert any(
        "Ventilation TVA 1 incohérente" in probleme
        for probleme in pipeline.controler_facture(centime_faux)
    )
    centime_85 = FactureExtraite(
        fournisseur_brut="ACME",
        numero_facture="F-7",
        date_facture="2026-01-15",
        montant_ht=100,
        montant_tva_total=0.01,
        montant_ttc=100.01,
        ventilation_tva=[LigneTVA(taux=8.5, base_ht=100, montant_tva=0.01)],
        est_un_avoir=False,
    )
    assert any(
        "sans compte comptable" in probleme
        for probleme in pipeline.controler_facture(centime_85)
    )
    invalide = FactureExtraite(
        fournisseur_brut="",
        numero_facture="",
        date_facture="2099-01-01",
        montant_ht=0,
        montant_tva_total=0,
        montant_ttc=10,
        est_un_avoir=False,
    )
    problemes = pipeline.controler_facture(invalide)
    assert problemes
    assert any("date" in probleme.lower() for probleme in problemes)

    devise_gbp = valide.model_copy(update={"devise": "GBP"})
    assert any(
        "Devise étrangère (GBP)" in probleme
        for probleme in pipeline.controler_facture(devise_gbp)
    )
    autoliquidation = valide.model_copy(update={"autoliquidation": True})
    assert any(
        "Autoliquidation" in probleme
        for probleme in pipeline.controler_facture(autoliquidation)
    )
    assert pipeline.controler_facture(valide.model_copy(update={"devise": "EUR"})) == []


def test_helpers_pipeline(chemins: Chemins) -> None:
    assert pipeline._chemin_libre(chemins.entree, "x.pdf").name == "x.pdf"
    assert pipeline._slug_court("Été / 2026", 20) == "ETE_2026"
    assert pipeline._nom_archive(
        FactureExtraite(
            fournisseur_brut="ACME",
            numero_facture="F/1",
            date_facture="2026-01-15",
            montant_ht=1,
            montant_tva_total=0,
            montant_ttc=1,
            est_un_avoir=False,
        ),
        "ACME",
    ).endswith("F_1.pdf")


def test_etapes_boites_et_zip(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    assert pipeline.etape_gmail(False, chemins) == 0
    assert pipeline.etape_outlook(False, chemins) == 0
    monkeypatch.setattr(pipeline.gmail_fetcher, "recuperer_factures", lambda *_a, **_k: ["a", "b"])
    assert pipeline.etape_gmail(True, chemins) == 2

    def echouer(*_args: object, **_kwargs: object) -> list[str]:
        raise OSError("reseau")

    monkeypatch.setattr(pipeline.gmail_fetcher, "recuperer_factures", echouer)
    assert pipeline.etape_gmail(True, chemins) == 0
    monkeypatch.setattr(pipeline.outlook_fetcher, "est_configure", lambda: False)
    assert pipeline.etape_outlook(True, chemins) == 0
    monkeypatch.setattr(pipeline.outlook_fetcher, "est_configure", lambda: True)
    monkeypatch.setattr(pipeline.outlook_fetcher, "est_connecte", lambda: True)
    monkeypatch.setattr(pipeline.outlook_fetcher, "recuperer_factures", lambda *_a, **_k: ["c"])
    assert pipeline.etape_outlook(True, chemins) == 1

    archive = chemins.entree / "lot.zip"
    with zipfile.ZipFile(archive, "w") as conteneur:
        conteneur.writestr("facture.pdf", b"%PDF-1.4 test")
        conteneur.writestr("notice.txt", b"pas un pdf")
    assert pipeline.etape_zip(chemins) == 1
    assert (chemins.entree / "facture.pdf").is_file()
    assert (chemins.archives_zip / "lot.zip").is_file()


def test_ecrire_anomalie_et_ecarter(chemins: Chemins) -> None:
    pdf = chemins.entree / "illisible.pdf"
    pdf.write_bytes(b"%PDF")
    destination = pipeline._ecrire_anomalie(pdf, chemins, "Test", ["detail"])
    assert destination is not None
    assert (chemins.a_verifier / "illisible_ANOMALIE.txt").is_file()

    devis = chemins.entree / "devis.pdf"
    devis.write_bytes(b"%PDF")
    destination = pipeline._ecarter_document(devis, chemins, "devis")
    assert destination.is_file()
    assert destination.parent == chemins.ecartes

    doublon = chemins.entree / "doublon.pdf"
    doublon.write_bytes(b"%PDF")
    destination = pipeline._ecarter_doublon(doublon, chemins, "deja vu")
    assert destination.is_file()
    assert destination.parent == chemins.doublons


def test_archiver_et_rattacher(chemins: Chemins, base: BaseFactures) -> None:
    pdf = chemins.entree / "source.pdf"
    pdf.write_bytes(b"%PDF")
    destination, relatif = pipeline._archiver_depuis_valeurs(
        pdf, "ACME SARL", "2026-01-15", "F-001", chemins
    )
    assert destination.is_file()
    assert relatif.startswith("archives/")

    facture = FactureExtraite(
        fournisseur_brut="ACME SARL",
        numero_facture="F-002",
        date_facture="2026-01-16",
        montant_ht=10,
        montant_tva_total=2,
        montant_ttc=12,
        est_un_avoir=False,
    )
    identifiant = base.enregistrer(facture, "9" * 64, "test", "f.pdf")
    existante = base.obtenir(identifiant)
    assert pipeline._archive_manquante(existante, chemins)
    nouveau = chemins.entree / "renvoi.pdf"
    nouveau.write_bytes(b"%PDF renvoi")
    bilan = pipeline.Bilan()
    pipeline._rattacher_archive(nouveau, base, existante, chemins, bilan, None)
    assert len(bilan.archives) == 1
    assert not pipeline._archive_manquante(base.obtenir(identifiant), chemins)


def test_document_non_comptable(chemins: Chemins) -> None:
    assert pipeline._document_non_comptable(Path("conditions-generales-2026.pdf"))
    assert pipeline._document_non_comptable(Path("mentions-legales.pdf"))
    assert pipeline._document_non_comptable(Path("terms-and-conditions.pdf"))
    assert not pipeline._document_non_comptable(Path("facture.pdf"))
    assert not pipeline._document_non_comptable(Path("LICENCE_2026.pdf"))
    assert not pipeline._document_non_comptable(Path("TERMS_2026.pdf"))
    assert not pipeline._document_non_comptable(Path("REFUND_2026.pdf"))
    assert not pipeline._document_non_comptable(Path("CGV_2026.pdf"))
    assert not pipeline._document_non_comptable(Path("CGU_2026.pdf"))
    assert not pipeline._document_non_comptable(Path("EULA_2026.pdf"))
    assert not pipeline._document_non_comptable(Path("RGPD_2026.pdf"))
    assert not pipeline._document_non_comptable(Path("PRIVACY_2026.pdf"))


def test_controler_toutes_les_anomalies() -> None:
    base = FactureExtraite.model_construct(
        type_document="devis",
        fournisseur_brut="",
        numero_facture="",
        date_facture="1800-01-01",
        montant_ht=-1.0,
        montant_tva_total=10_000_001.0,
        montant_ttc=0.0,
        ventilation_tva=[
            LigneTVA.model_construct(taux=7.0, base_ht=-1.0, montant_tva=10_000_001.0)
        ],
        est_un_avoir=True,
    )
    problemes = pipeline.controler_facture(base)
    assert len(problemes) >= 8
    assert any("Type de document" in probleme for probleme in problemes)
    assert any("mathématique" in probleme for probleme in problemes)

    incoherente = FactureExtraite(
        fournisseur_brut="ACME",
        numero_facture="F-1",
        date_facture="2026-01-15",
        montant_ht=100,
        montant_tva_total=30,
        montant_ttc=130,
        ventilation_tva=[LigneTVA(taux=20, base_ht=100, montant_tva=20)],
        est_un_avoir=False,
    )
    assert any("Ventilation" in probleme for probleme in pipeline.controler_facture(incoherente))


def test_traiter_pdf_anomalies_et_doublons(chemins: Chemins) -> None:
    vide = chemins.entree / "illisible.pdf"
    vide.write_bytes(b"pas un pdf")
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(vide, BaseFactures(chemins.base_db), bilan, chemins, utiliser_ia=False)
    assert bilan.a_verifier == ["illisible.pdf"]

    conditions = chemins.entree / "conditions-generales-2026.pdf"
    conditions.write_bytes(b"%PDF")
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(conditions, BaseFactures(chemins.base_db), bilan, chemins, utiliser_ia=False)
    assert bilan.ecartes == ["conditions-generales-2026.pdf"]

    _creer_pdf(chemins.entree / "facture.pdf")
    base = BaseFactures(chemins.base_db)
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(chemins.entree / "facture.pdf", base, bilan, chemins, utiliser_ia=False)
    assert len(bilan.archives) == 1
    doublon = chemins.entree / "doublon.pdf"
    # Le PDF source a ete deplace : recreer un renvoi identique depuis l'archive.
    archive = next(chemins.archives.rglob("*.pdf"))
    doublon.write_bytes(archive.read_bytes())
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(doublon, base, bilan, chemins, utiliser_ia=False)
    assert bilan.doublons == ["doublon.pdf"]


def test_executer_erreurs_non_bloquantes(chemins: Chemins, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(pipeline.excel_manager, "synchroniser", lambda *_a, **_k: (_ for _ in ()).throw(OSError("Excel")))
    monkeypatch.setattr(pipeline.export_comptable, "preparer", lambda *_a, **_k: (_ for _ in ()).throw(OSError("comptable")))
    monkeypatch.setattr(pipeline.sauvegarde, "si_besoin", lambda *_a, **_k: (_ for _ in ()).throw(OSError("sauvegarde")))
    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
    )
    assert bilan.avertissements


def test_configurer_journalisation(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(pipeline, "LOG_DIR", tmp_path)
    pipeline.configurer_journalisation(verbose=True)
    assert (tmp_path).is_dir()


def _facture_test() -> FactureExtraite:
    return FactureExtraite(
        fournisseur_brut="ACME SARL",
        numero_facture="F-2026-100",
        date_facture="2026-01-15",
        montant_ht=100,
        montant_tva_total=20,
        montant_ttc=120,
        ventilation_tva=[LigneTVA(taux=20, base_ht=100, montant_tva=20)],
        est_un_avoir=False,
    )


def test_traiter_pdf_branches(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    pdf = chemins.entree / "facture.pdf"
    pdf.write_bytes(b"%PDF factice")
    monkeypatch.setattr(
        pipeline, "extraire_facture", lambda *_a, **_k: (_facture_test(), "Factur-X")
    )

    devis = FactureExtraite(
        type_document="devis",
        fournisseur_brut="ACME SARL",
        numero_facture="D-1",
        date_facture="2026-01-15",
        montant_ht=10,
        montant_tva_total=2,
        montant_ttc=12,
        est_un_avoir=False,
    )
    monkeypatch.setattr(pipeline, "extraire_facture", lambda *_a, **_k: (devis, "Factur-X"))
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(pdf, base, bilan, chemins, utiliser_ia=False)
    assert bilan.ecartes == ["facture.pdf"]
    assert (chemins.ecartes / "facture.pdf").is_file()

    pdf.write_bytes(b"%PDF factice 2")
    incoherente = _facture_test().model_copy(update={"montant_ttc": 999.0})
    monkeypatch.setattr(
        pipeline, "extraire_facture", lambda *_a, **_k: (incoherente, "Factur-X")
    )
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(pdf, base, bilan, chemins, utiliser_ia=False)
    assert bilan.a_verifier == []
    assert bilan.a_valider == ["facture.pdf"]

    pdf.write_bytes(b"%PDF factice 3")
    monkeypatch.setattr(
        pipeline, "extraire_facture", lambda *_a, **_k: (_facture_test(), "Factur-X")
    )
    # La facture incoherente lue juste avant est en attente de validation :
    # on la retire pour simuler une facture deja enregistree par un autre tri.
    for en_attente in base.factures_a_valider():
        base.supprimer_a_valider(en_attente.id)
    base.enregistrer(_facture_test(), "7" * 64, "test", "x.pdf")
    monkeypatch.setattr(pipeline, "_archive_manquante", lambda *_a, **_k: False)
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(pdf, base, bilan, chemins, utiliser_ia=False)
    assert bilan.doublons == ["facture.pdf"]


def test_traiter_pdf_type_autre_attend_validation(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    pdf = chemins.entree / "autre.pdf"
    pdf.write_bytes(b"%PDF autre")
    autre = _facture_test().model_copy(update={"type_document": "autre"})
    monkeypatch.setattr(pipeline, "extraire_facture", lambda *_a, **_k: (autre, "Factur-X"))
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(pdf, base, bilan, chemins, utiliser_ia=False)
    assert bilan.a_verifier == []
    assert bilan.a_valider == ["autre.pdf"]
    assert bilan.archives == []
    assert base.compter() == 0
    assert (chemins.a_verifier / "autre.pdf").is_file()


def test_facture_proforma_est_ecartee_sans_comptabilisation(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    pdf = chemins.entree / "proforma.pdf"
    pdf.write_bytes(b"%PDF proforma")
    proforma = FactureExtraite(
        **{
            **_facture_test().model_dump(),
            "type_document": "Facture proforma",
            "numero_facture": "PRO-1",
        }
    )
    assert proforma.type_document == "devis"
    monkeypatch.setattr(
        pipeline, "extraire_facture", lambda *_a, **_k: (proforma, "IA Gemini")
    )
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(pdf, base, bilan, chemins, utiliser_ia=False)
    assert bilan.ecartes == ["proforma.pdf"]
    assert bilan.archives == []
    assert bilan.a_verifier == []
    assert base.compter() == 0
    assert (chemins.ecartes / "proforma.pdf").is_file()


@pytest.mark.parametrize(
    ("champs", "attendu"),
    [
        ({"devise": "GBP"}, "Devise étrangère (GBP)"),
        ({"devise": "CHF"}, "Devise étrangère (CHF)"),
        ({"autoliquidation": True}, "Autoliquidation"),
    ],
)
def test_facture_en_devise_etrangere_ou_autoliquidation_va_a_verifier(
    chemins: Chemins,
    monkeypatch: pytest.MonkeyPatch,
    champs: dict[str, object],
    attendu: str,
) -> None:
    base = BaseFactures(chemins.base_db)
    pdf = chemins.entree / "facture.pdf"
    pdf.write_bytes(b"%PDF devise")
    facture = FactureExtraite(**{**_facture_test().model_dump(), **champs})
    monkeypatch.setattr(
        pipeline, "extraire_facture", lambda *_a, **_k: (facture, "IA Gemini")
    )
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(pdf, base, bilan, chemins, utiliser_ia=False)
    assert bilan.a_verifier == []
    assert bilan.a_valider == ["facture.pdf"]
    assert bilan.archives == []
    assert base.compter() == 0
    rapport = (chemins.a_verifier / "facture_ANOMALIE.txt").read_text("utf-8")
    assert attendu in rapport
    assert "Contrôle de la facture" in rapport
    messages = [
        evenement.message
        for evenement in bilan.evenements
        if evenement.fichier == "facture.pdf"
    ]
    assert messages
    assert "Écart de calcul" not in messages[-1]
    assert attendu in messages[-1]


def test_avoir_du_meme_numero_que_sa_facture_est_accepte(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    facture = _facture_test()
    id_facture = base.enregistrer(facture, "1" * 64, "test", "f.pdf")
    avoir = _avoir_test(
        numero_facture=facture.numero_facture,
        numero_facture_origine=facture.numero_facture,
    )
    bilan = _traiter_avoir(
        chemins, base, monkeypatch, avoir, nom="avoir-meme-numero.pdf"
    )
    assert bilan.a_verifier == []
    assert bilan.doublons == []
    assert len(bilan.archives) == 1
    assert base.compter() == 2
    en_base = base.facture_par_entite(
        "ACME SARL", facture.numero_facture, "AVOIR"
    )
    assert en_base is not None
    assert en_base.facture_origine_id == id_facture
    assert base.facture_origine("ACME SARL", facture.numero_facture).id == id_facture


@pytest.mark.parametrize("nom", ["LICENCE_2026.pdf", "CGV_2026.pdf"])
def test_un_nom_ambigu_est_lu_comme_une_facture(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch, nom: str
) -> None:
    base = BaseFactures(chemins.base_db)
    pdf = chemins.entree / nom
    pdf.write_bytes(b"%PDF licence")
    monkeypatch.setattr(
        pipeline, "extraire_facture", lambda *_a, **_k: (_facture_test(), "Factur-X")
    )
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(pdf, base, bilan, chemins, utiliser_ia=False)
    assert bilan.ecartes == []
    assert len(bilan.archives) == 1
    assert base.compter() == 1


def test_ancienne_facture_sans_forme_juridique_attend_validation(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    ancienne = _facture_test().model_copy(
        update={"fournisseur_brut": "ACME", "numero_facture": "F-1"}
    )
    base.enregistrer(ancienne, "a" * 64, "test", "ancienne.pdf")
    nouvelle = _facture_test().model_copy(
        update={"fournisseur_brut": "ACME SARL", "numero_facture": "F-1"}
    )
    pdf = chemins.entree / "nouvelle.pdf"
    pdf.write_bytes(b"%PDF nouvelle")
    monkeypatch.setattr(
        pipeline, "extraire_facture", lambda *_a, **_k: (nouvelle, "Factur-X")
    )

    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(pdf, base, bilan, chemins, utiliser_ia=False)

    assert bilan.a_verifier == []
    assert bilan.a_valider == ["nouvelle.pdf"]
    assert bilan.doublons == []
    assert base.compter() == 1
    assert (chemins.a_verifier / "nouvelle.pdf").is_file()


def test_pipeline_ne_confond_pas_deux_entites_juridiques(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    facture_sas = _facture_test().model_copy(
        update={"fournisseur_brut": "ACME SAS", "numero_facture": "F-1"}
    )
    facture_sarl = _facture_test().model_copy(
        update={"fournisseur_brut": "ACME SARL", "numero_facture": "F-1"}
    )

    def extraire(pdf: Path, **_kwargs: object) -> tuple[FactureExtraite, str]:
        return (facture_sas if pdf.name == "sas.pdf" else facture_sarl, "Factur-X")

    monkeypatch.setattr(pipeline, "extraire_facture", extraire)
    premier = chemins.entree / "sas.pdf"
    second = chemins.entree / "sarl.pdf"
    premier.write_bytes(b"%PDF sas")
    second.write_bytes(b"%PDF sarl")

    bilan_un = pipeline.Bilan()
    pipeline.traiter_pdf(premier, base, bilan_un, chemins, utiliser_ia=False)
    bilan_deux = pipeline.Bilan()
    pipeline.traiter_pdf(second, base, bilan_deux, chemins, utiliser_ia=False)

    assert len(bilan_un.archives) == 1
    assert len(bilan_deux.archives) == 1
    assert bilan_un.doublons == []
    assert bilan_deux.doublons == []
    assert base.compter() == 2


def test_traiter_pdf_erreurs_rangement(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    pdf = chemins.entree / "facture.pdf"
    pdf.write_bytes(b"%PDF factice")
    monkeypatch.setattr(
        pipeline, "extraire_facture", lambda *_a, **_k: (_facture_test(), "Factur-X")
    )
    archiver = pipeline._archiver
    monkeypatch.setattr(pipeline, "_archiver", lambda *_a, **_k: (_ for _ in ()).throw(OSError("disque")))
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(pdf, base, bilan, chemins, utiliser_ia=False)
    assert bilan.erreurs == ["facture.pdf"]
    assert base.compter() == 0

    monkeypatch.setattr(pipeline, "_archiver", archiver)

    def definir_archive_impossible(*_args: object, **_kwargs: object) -> None:
        raise OSError("sqlite")

    monkeypatch.setattr(base, "definir_archive", definir_archive_impossible)
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(pdf, base, bilan, chemins, utiliser_ia=False)
    assert bilan.avertissements


def test_mettre_a_jour_tableaux_et_avertissement(
    chemins: Chemins, base: BaseFactures, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(pipeline.excel_manager, "synchroniser", lambda *_a, **_k: (_ for _ in ()).throw(OSError("ouvert")))
    assert pipeline._mettre_a_jour_tableaux(base, chemins)
    bilan = pipeline.Bilan()
    pipeline._ajouter_avertissement(bilan, "alerte")
    assert bilan.avertissements == ["alerte"]
    recus: list[object] = []
    pipeline._notifier(bilan, recus.append, pipeline.Evenement("info"))
    assert recus

    def suivi_en_erreur(_evenement: object) -> None:
        raise RuntimeError("interface")

    pipeline._notifier(bilan, suivi_en_erreur, pipeline.Evenement("info"))


def test_deplacer_et_anomalie_en_erreur(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    pdf = chemins.entree / "x.pdf"
    pdf.write_bytes(b"%PDF")
    assert pipeline._deplacer(pdf, chemins.entree / "y.pdf") is True
    assert pipeline._deplacer(pdf, chemins.entree / "absent" / "x.pdf") is False
    shutil.rmtree(chemins.a_verifier)
    chemins.a_verifier.write_text("fichier", encoding="utf-8")
    assert pipeline._ecrire_anomalie(pdf, chemins, "Test", []) is None


def test_journalisation_et_date_limite(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    racine = logging.getLogger()
    anciens = racine.handlers[:]
    racine.handlers.clear()
    monkeypatch.setattr(pipeline, "LOG_DIR", tmp_path)
    pipeline.configurer_journalisation(verbose=True)
    racine.handlers[:] = anciens
    assert (tmp_path / "pipeline.log").is_file()

    class DateProxy:
        def today(self) -> date:
            return date(2024, 2, 29)

        def __call__(self, *args: object) -> date:
            return date(*args)  # type: ignore[arg-type]

    monkeypatch.setattr(pipeline, "date", DateProxy())
    assert pipeline._limite_future() == date(2025, 2, 28)


def test_ecarter_erreurs_et_controler(chemins: Chemins) -> None:
    fichier = chemins.entree / "x.pdf"
    fichier.write_bytes(b"%PDF")
    shutil.rmtree(chemins.ecartes)
    chemins.ecartes.write_text("occupe", encoding="utf-8")
    assert pipeline._ecarter_document(fichier, chemins, "devis") == fichier
    shutil.rmtree(chemins.doublons)
    chemins.doublons.write_text("occupe", encoding="utf-8")
    assert pipeline._ecarter_doublon(fichier, chemins, "motif") == fichier

    sans_date = FactureExtraite.model_construct(
        type_document="avoir",
        fournisseur_brut="INCONNU",
        numero_facture="X",
        date_facture="",
        montant_ht=float("nan"),
        montant_tva_total=0,
        montant_ttc=0,
        ventilation_tva=[LigneTVA.model_construct(taux=20, base_ht=-1, montant_tva=-1)],
        est_un_avoir=False,
    )
    problemes = pipeline.controler_facture(sans_date)
    assert any("Date de facture absente" in probleme for probleme in problemes)
    assert any("Type de document incohérent" in probleme for probleme in problemes)
    assert any("non finie" in probleme for probleme in problemes)

    date_invalide = FactureExtraite.model_construct(
        type_document="facture",
        fournisseur_brut="ACME",
        numero_facture="X",
        date_facture="pas-une-date",
        montant_ht=1,
        montant_tva_total=0,
        montant_ttc=1,
        ventilation_tva=[],
        est_un_avoir=False,
    )
    assert any("illisible" in p for p in pipeline.controler_facture(date_invalide))


def test_zip_et_outlook_erreurs(chemins: Chemins, monkeypatch: pytest.MonkeyPatch) -> None:
    archive = chemins.entree / "bad.zip"
    archive.write_bytes(b"pas un zip")
    assert pipeline.etape_zip(chemins) == 0
    monkeypatch.setattr(pipeline.outlook_fetcher, "est_configure", lambda: True)
    monkeypatch.setattr(pipeline.outlook_fetcher, "est_connecte", lambda: True)
    monkeypatch.setattr(
        pipeline.outlook_fetcher,
        "recuperer_factures",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("reseau")),
    )
    assert pipeline.etape_outlook(True, chemins) == 0


def test_rattacher_et_simulation(
    chemins: Chemins, base: BaseFactures, monkeypatch: pytest.MonkeyPatch
) -> None:
    facture = _facture_test()
    identifiant = base.enregistrer(facture, "8" * 64, "test", "x.pdf")
    existante = base.obtenir(identifiant)
    pdf = chemins.entree / "renvoi.pdf"
    pdf.write_bytes(b"%PDF")

    def echouer(*_args: object, **_kwargs: object) -> None:
        raise OSError("sqlite")

    monkeypatch.setattr(base, "definir_archive", echouer)
    bilan = pipeline.Bilan()
    pipeline._rattacher_archive(pdf, base, existante, chemins, bilan, None)
    assert bilan.erreurs == ["renvoi.pdf"]

    monkeypatch.setattr(base, "definir_archive", lambda *_a, **_k: None)
    monkeypatch.setattr(pipeline, "extraire_facture", lambda *_a, **_k: (facture, "Factur-X"))
    simulation = pipeline.Simulation(cles={("ACME", "F-2026-100")})
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(pdf, base, bilan, chemins, utiliser_ia=False, simulation=simulation)
    assert bilan.doublons == ["renvoi.pdf"]


def test_la_copie_externe_du_tri_se_fait_apres_le_verrou(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, chemins: Chemins
) -> None:
    class VerrouFactice:
        actif = False

        def __init__(self, *_args: object, **_kwargs: object) -> None:
            pass

        def __enter__(self) -> "VerrouFactice":
            VerrouFactice.actif = True
            return self

        def __exit__(self, *_args: object) -> None:
            VerrouFactice.actif = False

    monkeypatch.setattr(pipeline, "Verrou", VerrouFactice)
    monkeypatch.setattr(pipeline, "verifier_chemins_travail", lambda _chemins: None)
    monkeypatch.setattr(pipeline.correction_avoir, "reprendre", lambda _chemins: None)
    bilan = pipeline.Bilan()
    source = tmp_path / ".copie-2026-12-14-test"
    source.mkdir()
    bilan.sauvegarde_copie = source
    bilan.sauvegarde_copie_nom = "2026-12-14"
    monkeypatch.setattr(pipeline, "_executer_sans_verrou", lambda **_kwargs: bilan)
    vus: list[bool] = []

    def demande(
        source_copie: Path,
        _chemins: Chemins,
        nom_copie: str = "",
        racine: Path | None = None,
    ) -> bool:
        vus.append(VerrouFactice.actif)
        pipeline.sauvegarde.oublier_source_copie(source_copie)
        return True

    monkeypatch.setattr(pipeline.sauvegarde, "demander_copie", demande)
    resultat = pipeline.executer(chemins=chemins)

    assert resultat is bilan
    assert vus == [False]
    assert not source.exists()


def test_le_tri_ne_bloque_pas_sur_une_copie_lente(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, chemins: Chemins
) -> None:
    monkeypatch.setattr(pipeline, "verifier_chemins_travail", lambda _chemins: None)
    monkeypatch.setattr(pipeline.correction_avoir, "reprendre", lambda _chemins: None)
    bilan = pipeline.Bilan()
    source = tmp_path / ".copie-2026-12-14-test"
    source.mkdir()
    bilan.sauvegarde_copie = source
    bilan.sauvegarde_copie_nom = "2026-12-14"
    monkeypatch.setattr(pipeline, "_executer_sans_verrou", lambda **_kwargs: bilan)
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

    monkeypatch.setattr(pipeline.sauvegarde, "copier_si_configure", copie_lente)
    minuteur = threading.Timer(2.0, fini.set)
    minuteur.start()
    try:
        debut = time.monotonic()
        resultat = pipeline.executer(
            chemins=replace(chemins, copie_sauvegardes=tmp_path / "copie")
        )
        duree = time.monotonic() - debut
    finally:
        minuteur.cancel()
        fini.set()

    assert resultat is bilan
    assert duree < 1.0
    assert commence.wait(5.0)
    pipeline.sauvegarde.attendre_copies()
    assert not source.exists()


def test_executer_utilise_le_verrou_et_le_dossier_de_sauvegarde_du_contexte(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    recus: dict[str, object] = {}

    class FauxVerrou:
        def __init__(self, nom: str = "operations", chemin: object = None) -> None:
            recus["nom"] = nom
            recus["chemin"] = chemin

        def __enter__(self) -> "FauxVerrou":
            return self

        def __exit__(self, *_args: object) -> None:
            return None

    appels: list[tuple[object, ...]] = []
    monkeypatch.setattr(pipeline, "Verrou", FauxVerrou)
    monkeypatch.setattr(pipeline, "verifier_chemins_travail", lambda _chemins: None)
    monkeypatch.setattr(pipeline.correction_avoir, "reprendre", lambda _chemins: None)
    monkeypatch.setattr(
        pipeline.sauvegarde,
        "si_besoin",
        lambda *args, **_kwargs: appels.append(args) or None,
    )

    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
    )

    assert bilan.erreurs == []
    assert recus == {"nom": "operations", "chemin": chemins.verrou}
    assert appels == [(chemins, chemins.sauvegardes)]


def test_main_signale_une_copie_externe_echouee(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(pipeline, "configurer_journalisation", lambda *_a, **_k: None)
    monkeypatch.setattr(pipeline, "executer", lambda **_kwargs: pipeline.Bilan())
    monkeypatch.setattr(
        pipeline.sauvegarde,
        "attendre_copies",
        lambda: [{"ok": False, "message": "Le disque externe est absent."}],
    )

    assert pipeline.main(["--sans-gmail", "--sans-outlook", "--sans-ia"]) == 2


def test_main_erreurs(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(pipeline, "configurer_journalisation", lambda *_a, **_k: None)

    def refus(**_kwargs: object) -> pipeline.Bilan:
        raise pipeline.CheminDangereux("refus")

    monkeypatch.setattr(pipeline, "executer", refus)
    assert pipeline.main([]) == 1

    def verrou(**_kwargs: object) -> pipeline.Bilan:
        raise pipeline.VerrouOccupe("occupe")

    monkeypatch.setattr(pipeline, "executer", verrou)
    assert pipeline.main([]) == 1

    def panne(**_kwargs: object) -> pipeline.Bilan:
        raise RuntimeError("panne")

    monkeypatch.setattr(pipeline, "executer", panne)
    assert pipeline.main([]) == 1


def test_main_et_resume(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(pipeline, "configurer_journalisation", lambda *_a, **_k: None)
    monkeypatch.setattr(pipeline, "executer", lambda **_kwargs: pipeline.Bilan())
    monkeypatch.setattr(pipeline.sauvegarde, "attendre_copies", lambda: [])
    assert pipeline.main(["--sans-gmail", "--sans-outlook", "--sans-ia"]) == 0
    assert pipeline.Bilan().resume().startswith("0 facture")
    assert pipeline.Bilan().en_dict()["factures"] == 0


def _avoir_test(**kwargs: object) -> FactureExtraite:
    valeurs: dict[str, object] = {
        "type_document": "avoir",
        "fournisseur_brut": "ACME SARL",
        "numero_facture": "AV-2026-100",
        "date_facture": "2026-02-15",
        "montant_ht": 50.0,
        "ventilation_tva": [LigneTVA(taux=20.0, base_ht=50.0, montant_tva=10.0)],
        "montant_tva_total": 10.0,
        "montant_ttc": 60.0,
        "est_un_avoir": True,
        "numero_facture_origine": "F-2026-100",
    }
    valeurs.update(kwargs)
    return FactureExtraite(**valeurs)  # type: ignore[arg-type]


def _traiter_avoir(
    chemins: Chemins,
    base: BaseFactures,
    monkeypatch: pytest.MonkeyPatch,
    avoir: FactureExtraite,
    nom: str = "avoir.pdf",
    simulation: pipeline.Simulation | None = None,
) -> pipeline.Bilan:
    pdf = chemins.entree / nom
    pdf.write_bytes(b"%PDF avoir " + nom.encode("utf-8"))
    monkeypatch.setattr(
        pipeline, "extraire_facture", lambda *_a, **_k: (avoir, "Factur-X")
    )
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(
        pdf, base, bilan, chemins, utiliser_ia=False, simulation=simulation
    )
    return bilan


def test_avoir_rattache_a_sa_facture_d_origine(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    id_facture = base.enregistrer(_facture_test(), "1" * 64, "test", "f.pdf")
    bilan = _traiter_avoir(chemins, base, monkeypatch, _avoir_test())

    assert bilan.a_verifier == []
    assert bilan.erreurs == []
    assert len(bilan.archives) == 1
    avoir = base.facture_par_entite("ACME SARL", "AV-2026-100")
    assert avoir is not None
    assert avoir.facture_origine_id == id_facture
    assert [lie.id for lie in base.avoirs_lies(id_facture)] == [avoir.id]

    # Un second envoi du meme avoir reste un doublon, pas un avoir sans origine.
    bilan_doublon = _traiter_avoir(
        chemins, base, monkeypatch, _avoir_test(), nom="avoir-encore.pdf"
    )
    assert bilan_doublon.doublons == ["avoir-encore.pdf"]
    assert bilan_doublon.a_verifier == []
    assert base.compter() == 2


def test_avoir_sans_facture_d_origine_va_dans_a_verifier(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    base.enregistrer(_facture_test(), "1" * 64, "test", "f.pdf")

    sans_reference = _traiter_avoir(
        chemins,
        base,
        monkeypatch,
        _avoir_test(numero_facture_origine=""),
        nom="sans-reference.pdf",
    )
    assert sans_reference.a_verifier == ["sans-reference.pdf"]
    assert sans_reference.archives == []
    assert base.compter() == 1
    assert (chemins.a_verifier / "sans-reference.pdf").is_file()
    rapport = (chemins.a_verifier / "sans-reference_ANOMALIE.txt").read_text("utf-8")
    assert "Aucune facture d'origine" in rapport
    assert "Action : enregistrer la facture d'origine" in rapport

    inconnue = _traiter_avoir(
        chemins,
        base,
        monkeypatch,
        _avoir_test(numero_facture_origine="F-INCONNUE"),
        nom="inconnue.pdf",
    )
    assert inconnue.a_verifier == ["inconnue.pdf"]
    assert inconnue.archives == []
    assert base.compter() == 1
    rapport = (chemins.a_verifier / "inconnue_ANOMALIE.txt").read_text("utf-8")
    assert "F-INCONNUE" in rapport

    autre_entite = _traiter_avoir(
        chemins,
        base,
        monkeypatch,
        _avoir_test(fournisseur_brut="ACME SAS"),
        nom="autre-entite.pdf",
    )
    assert autre_entite.a_verifier == ["autre-entite.pdf"]
    assert base.compter() == 1


def test_avoir_qui_depasse_sa_facture_va_dans_a_verifier(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    base.enregistrer(_facture_test(), "1" * 64, "test", "f.pdf")

    trop_grand = _traiter_avoir(
        chemins,
        base,
        monkeypatch,
        _avoir_test(
            montant_ht=110.0,
            ventilation_tva=[LigneTVA(taux=20.0, base_ht=110.0, montant_tva=22.0)],
            montant_tva_total=22.0,
            montant_ttc=132.0,
        ),
        nom="trop-grand.pdf",
    )
    assert trop_grand.a_verifier == ["trop-grand.pdf"]
    assert trop_grand.archives == []
    assert base.compter() == 1
    rapport = (chemins.a_verifier / "trop-grand_ANOMALIE.txt").read_text("utf-8")
    assert "supérieur à la facture d'origine" in rapport
    assert "Action : corriger l'avoir" in rapport

    premier = _traiter_avoir(
        chemins,
        base,
        monkeypatch,
        _avoir_test(
            numero_facture="AV-2026-101",
            montant_ht=60.0,
            ventilation_tva=[LigneTVA(taux=20.0, base_ht=60.0, montant_tva=12.0)],
            montant_tva_total=12.0,
            montant_ttc=72.0,
        ),
        nom="premier.pdf",
    )
    assert premier.a_verifier == []
    assert len(premier.archives) == 1
    assert base.compter() == 2

    second = _traiter_avoir(
        chemins,
        base,
        monkeypatch,
        _avoir_test(
            numero_facture="AV-2026-102",
            montant_ht=50.0,
            ventilation_tva=[LigneTVA(taux=20.0, base_ht=50.0, montant_tva=10.0)],
            montant_tva_total=10.0,
            montant_ttc=60.0,
        ),
        nom="second.pdf",
    )
    assert second.a_verifier == ["second.pdf"]
    assert second.archives == []
    assert base.compter() == 2
    rapport = (chemins.a_verifier / "second_ANOMALIE.txt").read_text("utf-8")
    assert "110.00" in rapport


def test_avoir_tva_incoherente_va_dans_a_verifier(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    base.enregistrer(_facture_test(), "1" * 64, "test", "f.pdf")

    taux_different = _traiter_avoir(
        chemins,
        base,
        monkeypatch,
        _avoir_test(
            montant_ht=50.0,
            ventilation_tva=[LigneTVA(taux=10.0, base_ht=50.0, montant_tva=5.0)],
            montant_tva_total=5.0,
            montant_ttc=55.0,
        ),
        nom="taux-different.pdf",
    )
    assert taux_different.a_verifier == ["taux-different.pdf"]
    assert base.compter() == 1
    rapport = (chemins.a_verifier / "taux-different_ANOMALIE.txt").read_text("utf-8")
    assert "Taux de TVA 10 %" in rapport

    sans_tva = _traiter_avoir(
        chemins,
        base,
        monkeypatch,
        _avoir_test(
            numero_facture="AV-2026-103",
            montant_ht=50.0,
            ventilation_tva=[],
            montant_tva_total=0.0,
            montant_ttc=50.0,
        ),
        nom="sans-tva.pdf",
    )
    assert sans_tva.a_verifier == ["sans-tva.pdf"]
    assert base.compter() == 1
    rapport = (chemins.a_verifier / "sans-tva_ANOMALIE.txt").read_text("utf-8")
    assert "Taux de TVA 0 %" in rapport


def test_avoir_depasse_la_base_d_un_taux_de_la_facture(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    multi = FactureExtraite(
        fournisseur_brut="ACME SARL",
        numero_facture="F-MULTI",
        date_facture="2026-01-20",
        montant_ht=200.0,
        ventilation_tva=[
            LigneTVA(taux=20.0, base_ht=100.0, montant_tva=20.0),
            LigneTVA(taux=10.0, base_ht=100.0, montant_tva=10.0),
        ],
        montant_tva_total=30.0,
        montant_ttc=230.0,
        est_un_avoir=False,
    )
    base.enregistrer(multi, "2" * 64, "test", "multi.pdf")
    bilan = _traiter_avoir(
        chemins,
        base,
        monkeypatch,
        _avoir_test(
            numero_facture="AV-MULTI",
            numero_facture_origine="F-MULTI",
            montant_ht=120.0,
            ventilation_tva=[LigneTVA(taux=20.0, base_ht=120.0, montant_tva=24.0)],
            montant_tva_total=24.0,
            montant_ttc=144.0,
        ),
        nom="multi-avoir.pdf",
    )
    assert bilan.a_verifier == ["multi-avoir.pdf"]
    assert base.compter() == 1
    rapport = (chemins.a_verifier / "multi-avoir_ANOMALIE.txt").read_text("utf-8")
    assert "Base HT à 20 %" in rapport


def test_avoir_accepte_une_facture_sans_detail_par_taux(
    base: BaseFactures,
) -> None:
    repli = FactureExtraite(
        fournisseur_brut="ACME SARL",
        numero_facture="F-REPLI",
        date_facture="2026-01-15",
        montant_ht=100.0,
        ventilation_tva=[LigneTVA(taux=0.0, base_ht=100.0, montant_tva=20.0)],
        montant_tva_total=20.0,
        montant_ttc=120.0,
        est_un_avoir=False,
    )
    base.enregistrer(repli, "3" * 64, "test", "repli.pdf")
    origine, anomalies = pipeline._controler_avoir(
        _avoir_test(numero_facture_origine="F-REPLI"), "ACME", base
    )
    assert origine is not None
    assert origine.numero_facture == "F-REPLI"
    assert anomalies == []


def test_controler_avoir_signale_une_tva_trop_elevee(
    base: BaseFactures, facture: FactureExtraite
) -> None:
    base.enregistrer(facture, "4" * 64, "test", "f.pdf")
    avoir = _avoir_test(
        numero_facture_origine="F-2026-001",
        montant_ht=100.0,
        ventilation_tva=[LigneTVA(taux=20.0, base_ht=100.0, montant_tva=21.0)],
        montant_tva_total=21.0,
        montant_ttc=121.0,
    )
    origine, anomalies = pipeline._controler_avoir(avoir, "ACME", base)
    assert origine is not None
    assert any("TVA des avoirs" in anomalie for anomalie in anomalies)
    assert any("TVA à 20 %" in anomalie for anomalie in anomalies)


def test_avoir_sans_origine_en_simulation_va_a_verifier(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    simulation = pipeline.Simulation()
    bilan = _traiter_avoir(
        chemins,
        base,
        monkeypatch,
        _avoir_test(numero_facture_origine=""),
        nom="avoir-simule.pdf",
        simulation=simulation,
    )
    assert bilan.a_verifier == ["avoir-simule.pdf"]
    assert bilan.archives == []
    assert (chemins.entree / "avoir-simule.pdf").is_file()
    assert not list(chemins.a_verifier.glob("*.pdf"))
    assert base.compter() == 0


def test_avoir_ne_se_lie_pas_a_une_facture_sans_forme_juridique(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    ancienne = _facture_test().model_copy(update={"fournisseur_brut": "ACME"})
    base.enregistrer(ancienne, "1" * 64, "test", "f.pdf")
    bilan = _traiter_avoir(
        chemins, base, monkeypatch, _avoir_test(fournisseur_brut="ACME SARL")
    )
    assert bilan.a_verifier == ["avoir.pdf"]
    assert bilan.archives == []
    assert base.compter() == 1
    rapport = (chemins.a_verifier / "avoir_ANOMALIE.txt").read_text("utf-8")
    assert "forme juridique" in rapport


def test_avoir_avant_sa_facture_dans_le_meme_lot(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    facture = _facture_test()
    avoir = _avoir_test()

    def extraire(pdf: Path, **_kwargs: object) -> tuple[FactureExtraite, str]:
        return (avoir if pdf.name == "01_avoir.pdf" else facture, "Factur-X")

    monkeypatch.setattr(pipeline, "extraire_facture", extraire)
    (chemins.entree / "01_avoir.pdf").write_bytes(b"%PDF avoir")
    (chemins.entree / "02_facture.pdf").write_bytes(b"%PDF facture")

    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
    )

    assert bilan.erreurs == []
    assert bilan.a_verifier == []
    assert len(bilan.archives) == 2
    base = BaseFactures(chemins.base_db)
    facture_en_base = base.facture_par_entite("ACME SARL", "F-2026-100")
    avoir_en_base = base.facture_par_entite("ACME SARL", "AV-2026-100")
    assert facture_en_base is not None
    assert avoir_en_base is not None
    assert avoir_en_base.facture_origine_id == facture_en_base.id


def test_avoir_avant_sa_facture_en_simulation(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    facture = _facture_test()
    avoir = _avoir_test()

    def extraire(pdf: Path, **_kwargs: object) -> tuple[FactureExtraite, str]:
        return (avoir if pdf.name == "01_avoir.pdf" else facture, "Factur-X")

    monkeypatch.setattr(pipeline, "extraire_facture", extraire)
    (chemins.entree / "01_avoir.pdf").write_bytes(b"%PDF avoir")
    (chemins.entree / "02_facture.pdf").write_bytes(b"%PDF facture")

    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
        simulation=True,
    )

    assert bilan.a_verifier == []
    assert len(bilan.archives) == 2
    assert BaseFactures(chemins.base_db).compter() == 0
    assert (chemins.entree / "01_avoir.pdf").is_file()
