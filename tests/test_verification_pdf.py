"""Tests de la verification des PDF archives et de leur controle periodique."""

from __future__ import annotations

import json
from datetime import date, timedelta
from pathlib import Path

import pytest
from pypdf import PdfWriter

from src import excel_manager, export_comptable, verification_pdf
from src.config import Chemins
from src.database import BaseFactures
from src.extractor import FactureExtraite


def _xml_facturx() -> bytes:
    return b"""<?xml version="1.0" encoding="UTF-8"?>
<rsm:CrossIndustryInvoice xmlns:rsm="urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100"
 xmlns:ram="urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100"
 xmlns:udt="urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100">
 <rsm:ExchangedDocument><ram:ID>F-2026-001</ram:ID><ram:TypeCode>380</ram:TypeCode>
  <ram:IssueDateTime><udt:DateTimeString format="102">20260115</udt:DateTimeString></ram:IssueDateTime>
 </rsm:ExchangedDocument>
 <rsm:SupplyChainTradeTransaction>
  <ram:ApplicableHeaderTradeAgreement><ram:SellerTradeParty><ram:Name>ACME SARL</ram:Name></ram:SellerTradeParty></ram:ApplicableHeaderTradeAgreement>
  <ram:ApplicableHeaderTradeSettlement>
   <ram:ApplicableTradeTax><ram:BasisAmount>100.00</ram:BasisAmount><ram:RateApplicablePercent>20</ram:RateApplicablePercent><ram:CalculatedAmount>20.00</ram:CalculatedAmount></ram:ApplicableTradeTax>
   <ram:SpecifiedTradeSettlementHeaderMonetarySummation><ram:TaxBasisTotalAmount>100.00</ram:TaxBasisTotalAmount><ram:TaxTotalAmount>20.00</ram:TaxTotalAmount><ram:GrandTotalAmount>120.00</ram:GrandTotalAmount></ram:SpecifiedTradeSettlementHeaderMonetarySummation>
  </ram:ApplicableHeaderTradeSettlement>
 </rsm:SupplyChainTradeTransaction>
</rsm:CrossIndustryInvoice>
"""


def _pdf_facturx(chemin: Path) -> Path:
    chemin.parent.mkdir(parents=True, exist_ok=True)
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    redacteur.add_attachment("factur-x.xml", _xml_facturx())
    with chemin.open("wb") as flux:
        redacteur.write(flux)
    return chemin


def _pdf_simple(chemin: Path) -> Path:
    chemin.parent.mkdir(parents=True, exist_ok=True)
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    with chemin.open("wb") as flux:
        redacteur.write(flux)
    return chemin


# ---------------------------------------------------------------------------
# verification_pdf.verifier_pdf
# ---------------------------------------------------------------------------


def test_verifier_pdf_accepte_facturx_et_pdf_simple(tmp_path: Path) -> None:
    facturx = _pdf_facturx(tmp_path / "facturx.pdf")
    empreinte = verification_pdf.sha256(facturx)
    assert (
        verification_pdf.verifier_pdf(
            facturx, empreinte=empreinte, xml_facturx=True
        )
        == []
    )
    simple = _pdf_simple(tmp_path / "scan.pdf")
    assert verification_pdf.verifier_pdf(simple, xml_facturx=False) == []
    assert verification_pdf.facturx_attendu(_facturx_source()) is True
    assert verification_pdf.facturx_attendu(object()) is False


def _facturx_source() -> object:
    class _Facture:
        source = "Factur-X"

    return _Facture()


def test_verifier_pdf_refuse_un_pdf_tronque(tmp_path: Path) -> None:
    pdf = _pdf_facturx(tmp_path / "ok.pdf")
    donnees = pdf.read_bytes()
    tronque = tmp_path / "tronque.pdf"
    tronque.write_bytes(donnees[: len(donnees) // 2])
    problemes = verification_pdf.verifier_pdf(tronque, xml_facturx=True)
    assert any(
        "tronqué" in probleme or "illisible" in probleme for probleme in problemes
    )

    sans_fin = tmp_path / "sans-fin.pdf"
    sans_fin.write_bytes(donnees[:-5])
    assert any(
        "marque de fin absente" in probleme
        for probleme in verification_pdf.verifier_pdf(sans_fin)
    )


def test_verifier_pdf_refuse_empreinte_differente_et_fichier_invalide(
    tmp_path: Path,
) -> None:
    pdf = _pdf_simple(tmp_path / "ok.pdf")
    assert any(
        "Empreinte SHA-256" in probleme
        for probleme in verification_pdf.verifier_pdf(pdf, empreinte="0" * 64)
    )
    vide = tmp_path / "vide.pdf"
    vide.write_bytes(b"")
    assert verification_pdf.verifier_pdf(vide) == ["PDF vide"]
    assert any(
        "illisible" in probleme
        for probleme in verification_pdf.verifier_pdf(tmp_path / "absent.pdf")
    )


def test_verifier_pdf_refuse_xml_absent_ou_invalide(tmp_path: Path) -> None:
    simple = _pdf_simple(tmp_path / "scan.pdf")
    assert any(
        "XML Factur-X absent" in probleme
        for probleme in verification_pdf.verifier_pdf(simple, xml_facturx=True)
    )
    invalide = tmp_path / "invalide.pdf"
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    redacteur.add_attachment("factur-x.xml", b"<pas-un-factur-x/>")
    with invalide.open("wb") as flux:
        redacteur.write(flux)
    assert any(
        "illisible ou incomplet" in probleme
        for probleme in verification_pdf.verifier_pdf(invalide, xml_facturx=True)
    )


# ---------------------------------------------------------------------------
# verification_pdf.verifier_archives
# ---------------------------------------------------------------------------


def _archiver(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    pdf: Path,
    *,
    source: str = "Factur-X",
) -> int:
    identifiant = base.enregistrer(
        facture, verification_pdf.sha256(pdf), source, "facture.pdf"
    )
    base.definir_archive(identifiant, str(pdf))
    return identifiant


def test_verifier_archives_accepte_les_pdf_sains(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> None:
    pdf = _pdf_facturx(chemins.archives / "ACME" / "facture.pdf")
    _archiver(chemins, base, facture, pdf)
    rapport = verification_pdf.verifier_archives(base, chemins)
    assert rapport["ok"] is True
    assert rapport["verifiees"] == 1
    assert rapport["anomalies"] == []


def test_verifier_archives_accepte_pdf_ia_sans_xml(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> None:
    pdf = _pdf_simple(chemins.archives / "ACME" / "facture.pdf")
    _archiver(chemins, base, facture, pdf, source="IA Gemini")
    rapport = verification_pdf.verifier_archives(base, chemins)
    assert rapport["ok"] is True


def test_verifier_archives_signale_pdf_tronque(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> None:
    pdf = _pdf_facturx(chemins.archives / "ACME" / "facture.pdf")
    _archiver(chemins, base, facture, pdf)
    donnees = pdf.read_bytes()
    pdf.write_bytes(donnees[: len(donnees) // 2])
    rapport = verification_pdf.verifier_archives(base, chemins)
    assert rapport["ok"] is False
    assert rapport["verifiees"] == 1
    anomalie = rapport["anomalies"][0]
    assert "F-2026-001" in anomalie
    assert "tronqué" in anomalie or "illisible" in anomalie
    assert "Empreinte SHA-256" in anomalie


def test_verifier_archives_signale_xml_retire(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> None:
    pdf = _pdf_simple(chemins.archives / "ACME" / "facture.pdf")
    _archiver(chemins, base, facture, pdf)
    rapport = verification_pdf.verifier_archives(base, chemins)
    assert rapport["ok"] is False
    assert any(
        "XML Factur-X absent" in anomalie for anomalie in rapport["anomalies"]
    )


def test_verifier_archives_signale_pdf_absent(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> None:
    pdf = _pdf_facturx(chemins.archives / "ACME" / "facture.pdf")
    _archiver(chemins, base, facture, pdf)
    pdf.unlink()
    rapport = verification_pdf.verifier_archives(base, chemins)
    assert rapport["ok"] is False
    assert rapport["verifiees"] == 0
    assert any("introuvable" in anomalie for anomalie in rapport["anomalies"])


def test_verifier_archives_signale_pdf_orphelin_tronque(
    chemins: Chemins, base: BaseFactures
) -> None:
    orphelin = chemins.archives / "ACME" / "orphelin.PDF"
    orphelin.parent.mkdir(parents=True, exist_ok=True)
    orphelin.write_bytes(b"%PDF-1.4 tronque")
    rapport = verification_pdf.verifier_archives(base, chemins)
    assert rapport["ok"] is False
    assert rapport["verifiees"] == 1
    assert any("dans les archives" in anomalie for anomalie in rapport["anomalies"])


# ---------------------------------------------------------------------------
# verification_pdf.controler_periodiquement
# ---------------------------------------------------------------------------


def test_controler_periodiquement_une_fois_par_semaine(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> None:
    pdf = _pdf_facturx(chemins.archives / "ACME" / "facture.pdf")
    _archiver(chemins, base, facture, pdf)
    premier = date(2026, 3, 1)
    rapport = verification_pdf.controler_periodiquement(
        base, chemins, aujourd_hui=premier
    )
    assert rapport is not None
    assert rapport["ok"] is True
    etat = chemins.base_db.with_name(verification_pdf.FICHIER_ETAT)
    assert json.loads(etat.read_text(encoding="utf-8"))["derniere_verification"] == (
        "2026-03-01"
    )
    assert (
        verification_pdf.controler_periodiquement(
            base, chemins, aujourd_hui=premier + timedelta(days=6)
        )
        is None
    )
    suivant = verification_pdf.controler_periodiquement(
        base, chemins, aujourd_hui=premier + timedelta(days=7)
    )
    assert suivant is not None


@pytest.mark.parametrize("contenu", ["{pas du json", "[]", "null", "3"])
def test_controler_periodiquement_relance_si_etat_illisible(
    chemins: Chemins, base: BaseFactures, contenu: str
) -> None:
    etat = chemins.base_db.with_name(verification_pdf.FICHIER_ETAT)
    etat.write_text(contenu, encoding="utf-8")
    rapport = verification_pdf.controler_periodiquement(
        base, chemins, aujourd_hui=date(2026, 3, 1)
    )
    assert rapport is not None
    assert rapport["ok"] is True
    assert json.loads(etat.read_text(encoding="utf-8"))["verifiees"] == 0


def test_controler_periodiquement_ignore_une_date_future(
    chemins: Chemins, base: BaseFactures
) -> None:
    etat = chemins.base_db.with_name(verification_pdf.FICHIER_ETAT)
    etat.write_text(
        json.dumps({"derniere_verification": "2099-01-01", "ok": True}),
        encoding="utf-8",
    )
    rapport = verification_pdf.controler_periodiquement(
        base, chemins, aujourd_hui=date(2026, 3, 1)
    )
    assert rapport is not None
    assert json.loads(etat.read_text(encoding="utf-8"))["derniere_verification"] == (
        "2026-03-01"
    )


def test_anomalies_enregistrees_relues(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> None:
    pdf = _pdf_facturx(chemins.archives / "ACME" / "facture.pdf")
    _archiver(chemins, base, facture, pdf)
    pdf.unlink()
    rapport = verification_pdf.controler_periodiquement(
        base, chemins, aujourd_hui=date(2026, 3, 1)
    )
    assert rapport is not None and rapport["ok"] is False
    assert verification_pdf.anomalies_enregistrees(chemins) == rapport["anomalies"]


def test_anomalies_enregistrees_vide_si_etat_sain_ou_illisible(
    chemins: Chemins,
) -> None:
    assert verification_pdf.anomalies_enregistrees(chemins) == []
    etat = chemins.base_db.with_name(verification_pdf.FICHIER_ETAT)
    etat.write_text("[]", encoding="utf-8")
    assert verification_pdf.anomalies_enregistrees(chemins) == []
    etat.write_text('{"ok": false, "anomalies": "pas une liste"}', encoding="utf-8")
    assert verification_pdf.anomalies_enregistrees(chemins) == []


# ---------------------------------------------------------------------------
# Export comptable
# ---------------------------------------------------------------------------


def test_export_refuse_un_pdf_tronque_et_garde_ancien_dossier(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> None:
    pdf = _pdf_facturx(chemins.archives / "ACME" / "facture.pdf")
    _archiver(chemins, base, facture, pdf)
    donnees = pdf.read_bytes()
    pdf.write_bytes(donnees[: len(donnees) // 2])
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    ancien = chemins.comptable / "ancien.txt"
    ancien.parent.mkdir(parents=True, exist_ok=True)
    ancien.write_text("ancien", encoding="utf-8")

    resultat = export_comptable.preparer(base, chemins)

    assert resultat["ok"] is False
    assert any("tronqué" in str(a) for a in resultat["avertissements"])
    assert ancien.is_file()
    assert not (chemins.comptable / "ecritures_fec.txt").exists()


def test_verifier_pdf_exige_le_xml_facturx_dans_la_copie(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    tmp_path: Path,
) -> None:
    source = _pdf_simple(chemins.archives / "ACME" / "facture.pdf")
    _archiver(chemins, base, facture, source)
    dossier = tmp_path / "export"
    copie = dossier / "factures" / "2026-01" / "facture.pdf"
    copie.parent.mkdir(parents=True)
    copie.write_bytes(source.read_bytes())

    anomalies = export_comptable._verifier_pdf(
        dossier, base.toutes_les_factures(), chemins
    )

    assert anomalies == ["XML Factur-X absent du PDF (factures/2026-01/facture.pdf)"]
