"""Tests du controle de l'identite habituelle d'un fournisseur."""

from __future__ import annotations

import sqlite3
from pathlib import Path

import pytest
from pypdf import PdfWriter

from src import identite, pipeline, validation
from src.config import Chemins
from src.database import BaseFactures
from src.extractor import FactureExtraite, LigneTVA, extraire_depuis_xml


def _facture(numero: str = "F-2026-001", **champs: object) -> FactureExtraite:
    valeurs: dict[str, object] = {
        "type_document": "facture",
        "fournisseur_brut": "ACME SARL",
        "numero_facture": numero,
        "date_facture": "2026-01-15",
        "montant_ht": 100.0,
        "ventilation_tva": [LigneTVA(taux=20.0, base_ht=100.0, montant_tva=20.0)],
        "montant_tva_total": 20.0,
        "montant_ttc": 120.0,
        "est_un_avoir": False,
        "destinataire": "MON ENTREPRISE SAS",
        "siren": "123 456 789 00012",
        "numero_tva": "FR 12 345678901",
        "iban": "FR76 1234 5678 9012 3456 7890 123",
    }
    valeurs.update(champs)
    return FactureExtraite(**valeurs)  # type: ignore[arg-type]


def _traiter(
    chemins: Chemins,
    monkeypatch: pytest.MonkeyPatch,
    facture: FactureExtraite,
    nom: str,
) -> pipeline.Bilan:
    pdf = chemins.entree / nom
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    redacteur.add_metadata({"/Title": nom, "/Subject": nom})
    with pdf.open("wb") as flux:
        redacteur.write(flux)
    monkeypatch.setattr(
        pipeline, "extraire_facture", lambda *_a, **_k: (facture, "IA Gemini")
    )
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(
        pdf,
        BaseFactures(chemins.base_db),
        bilan,
        chemins,
        utiliser_ia=False,
    )
    return bilan


def test_nettoyage_et_comparaison_des_champs() -> None:
    assert identite.nettoyer_destinataire("  Mon   Entreprise  SAS ") == "Mon Entreprise SAS"
    assert identite.normaliser_siren("123 456 789 00012") == "123456789"
    assert identite.normaliser_siren("123456789") == "123456789"
    assert identite.normaliser_siren("") == ""
    assert identite.normaliser_tva("fr 12-345.678/901") == "FR12345678901"
    assert identite.normaliser_iban("fr76 1234-5678 9012") == "FR76123456789012"


def test_valeurs_factices_ou_invalides_ignorees() -> None:
    for valeur in ("N/A", "NEANT", "Non renseigné", "inconnu", "-"):
        assert identite.nettoyer_destinataire(valeur) == ""
        assert identite.normaliser_tva(valeur) == ""
        assert identite.normaliser_iban(valeur) == ""
    assert identite.normaliser_siren("06 12 34 56 78") == ""  # 10 chiffres
    assert identite.normaliser_siren("FR12345678901") == ""
    assert identite.normaliser_siren("000000000") == ""
    assert identite.normaliser_tva("FR12") == ""
    assert identite.normaliser_iban("ABC123") == ""
    factice = _facture(
        destinataire="N/A", siren="NEANT", numero_tva="Non renseigné", iban="N/A"
    )
    assert factice.destinataire == ""
    assert factice.siren == ""
    assert factice.numero_tva == ""
    assert factice.iban == ""
    connues = {
        "destinataire": {"MON ENTREPRISE SAS"},
        "siren": {"123456789"},
        "numero_tva": {"FR12345678901"},
        "iban": {"FR7612345678901234567890123"},
    }
    assert identite.controler(factice, connues) == []


def test_controler_accepte_valeurs_habituelles_et_vides() -> None:
    connues = {
        "destinataire": {"MON ENTREPRISE SAS"},
        "siren": {"123456789"},
        "numero_tva": {"FR12345678901"},
        "iban": {"FR7612345678901234567890123"},
    }
    assert identite.controler(_facture(), connues) == []

    # Variante de forme juridique sur le destinataire : meme entite.
    variante = _facture(destinataire="MON ENTREPRISE")
    assert identite.controler(variante, connues) == []

    # Champs absents : aucune anomalie d'identite.
    vide = _facture(destinataire="", siren="", numero_tva="", iban="")
    assert identite.controler(vide, connues) == []

    # Premiere facture d'un fournisseur : aucune valeur connue, rien a signaler.
    assert identite.controler(_facture(), {cle: set() for cle in connues}) == []


def test_controler_signale_les_quatre_ecarts() -> None:
    connues = {
        "destinataire": {"MON ENTREPRISE SAS"},
        "siren": {"123456789"},
        "numero_tva": {"FR12345678901"},
        "iban": {"FR7612345678901234567890123"},
    }
    autre = _facture(
        destinataire="AUTRE SOCIETE",
        siren="987654321",
        numero_tva="FR98765432101",
        iban="FR7600001111222233334444555",
    )
    motifs = identite.controler(autre, connues)
    assert len(motifs) == 4
    assert any(m.startswith("Destinataire inhabituel") and "AUTRE SOCIETE" in m for m in motifs)
    assert any(m.startswith("SIREN inhabituel") and "987654321" in m for m in motifs)
    assert any(m.startswith("Numéro de TVA inhabituel") for m in motifs)
    assert any(m.startswith("IBAN nouveau pour ce fournisseur") for m in motifs)


def _xml_cii_identite() -> bytes:
    return """<?xml version="1.0" encoding="UTF-8"?>
<rsm:CrossIndustryInvoice xmlns:rsm="urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100"
 xmlns:ram="urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100"
 xmlns:udt="urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100">
 <rsm:ExchangedDocument><ram:ID>F-ID-1</ram:ID><ram:TypeCode>380</ram:TypeCode>
  <ram:IssueDateTime><udt:DateTimeString format="102">20260115</udt:DateTimeString></ram:IssueDateTime>
 </rsm:ExchangedDocument>
 <rsm:SupplyChainTradeTransaction>
  <ram:ApplicableHeaderTradeAgreement>
   <ram:SellerTradeParty>
    <ram:Name>ACME SARL</ram:Name>
    <ram:SpecifiedLegalOrganization><ram:ID>123 456 789 00012</ram:ID></ram:SpecifiedLegalOrganization>
    <ram:SpecifiedTaxRegistration><ram:ID>FR 12 345678901</ram:ID></ram:SpecifiedTaxRegistration>
   </ram:SellerTradeParty>
   <ram:BuyerTradeParty><ram:Name>MON ENTREPRISE SAS</ram:Name></ram:BuyerTradeParty>
  </ram:ApplicableHeaderTradeAgreement>
  <ram:ApplicableHeaderTradeSettlement>
   <ram:InvoiceCurrencyCode>EUR</ram:InvoiceCurrencyCode>
   <ram:PayeePartyCreditorFinancialAccount><ram:IBANID>FR76 1234 5678 9012 3456 7890 123</ram:IBANID></ram:PayeePartyCreditorFinancialAccount>
   <ram:ApplicableTradeTax><ram:BasisAmount>100.00</ram:BasisAmount><ram:RateApplicablePercent>20</ram:RateApplicablePercent><ram:CalculatedAmount>20.00</ram:CalculatedAmount></ram:ApplicableTradeTax>
   <ram:SpecifiedTradeSettlementHeaderMonetarySummation><ram:TaxBasisTotalAmount>100.00</ram:TaxBasisTotalAmount><ram:TaxTotalAmount>20.00</ram:TaxTotalAmount><ram:GrandTotalAmount>120.00</ram:GrandTotalAmount></ram:SpecifiedTradeSettlementHeaderMonetarySummation>
  </ram:ApplicableHeaderTradeSettlement>
 </rsm:SupplyChainTradeTransaction>
</rsm:CrossIndustryInvoice>
""".encode()


def _xml_ubl_identite() -> bytes:
    return """<?xml version="1.0" encoding="UTF-8"?>
<Invoice xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2">
<ID>U-ID-1</ID><IssueDate>2026-02-01</IssueDate>
<AccountingSupplierParty><Party>
 <PartyName><Name>UBL SAS</Name></PartyName>
 <PartyLegalEntity><CompanyID>987 654 321 00015</CompanyID></PartyLegalEntity>
 <PartyTaxScheme><CompanyID>FR 98 765432101</CompanyID></PartyTaxScheme>
</Party></AccountingSupplierParty>
<AccountingCustomerParty><Party><PartyName><Name>MON ENTREPRISE SARL</Name></PartyName></Party></AccountingCustomerParty>
<PaymentMeans><PayeeFinancialAccount><ID>FR76 0000 1111 2222 3333 4444 555</ID></PayeeFinancialAccount></PaymentMeans>
<TaxTotal><TaxAmount>20.00</TaxAmount><TaxSubtotal><TaxableAmount>100.00</TaxableAmount><TaxAmount>20.00</TaxAmount><Percent>20</Percent></TaxSubtotal></TaxTotal>
<LegalMonetaryTotal><TaxExclusiveAmount>100.00</TaxExclusiveAmount><PayableAmount>120.00</PayableAmount></LegalMonetaryTotal>
</Invoice>
""".encode()


def test_extraction_identite_depuis_facturx_cii_et_ubl() -> None:
    cii = extraire_depuis_xml(_xml_cii_identite())
    assert cii is not None
    assert cii.destinataire == "MON ENTREPRISE SAS"
    assert cii.siren == "123456789"
    assert cii.numero_tva == "FR12345678901"
    assert cii.iban == "FR7612345678901234567890123"

    ubl = extraire_depuis_xml(_xml_ubl_identite())
    assert ubl is not None
    assert ubl.destinataire == "MON ENTREPRISE SARL"
    assert ubl.siren == "987654321"
    assert ubl.numero_tva == "FR98765432101"
    assert ubl.iban == "FR7600001111222233334444555"


def test_base_memorise_et_retrouve_l_identite_par_fournisseur(
    base: BaseFactures,
) -> None:
    facture = _facture()
    base.enregistrer(facture, "a" * 64, "test", "f.pdf")
    connues = base.identites_fournisseur("ACME SARL")
    assert connues == {
        "destinataire": {"MON ENTREPRISE SAS"},
        "siren": {"123456789"},
        "numero_tva": {"FR12345678901"},
        "iban": {"FR7612345678901234567890123"},
    }
    # Une autre entite juridique (SAS vs SARL) garde sa propre memoire.
    assert all(not valeurs for valeurs in base.identites_fournisseur("ACME SAS").values())


def test_base_migre_les_colonnes_d_identite(tmp_path: Path) -> None:
    chemin = tmp_path / "ancienne.db"
    connexion = sqlite3.connect(chemin)
    connexion.executescript(
        """
        CREATE TABLE factures (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sha256 TEXT NOT NULL UNIQUE,
            fournisseur TEXT NOT NULL,
            fournisseur_normalise TEXT NOT NULL,
            numero_facture TEXT NOT NULL,
            date_facture TEXT NOT NULL,
            type TEXT NOT NULL,
            montant_ht REAL NOT NULL,
            montant_tva_total REAL NOT NULL,
            montant_ttc REAL NOT NULL,
            ventilation_json TEXT NOT NULL DEFAULT '[]',
            source TEXT NOT NULL,
            fichier_source TEXT NOT NULL,
            fichier_archive TEXT NOT NULL DEFAULT '',
            horodatage TEXT NOT NULL DEFAULT (datetime('now')),
            UNIQUE (fournisseur_normalise, numero_facture)
        );
        CREATE TABLE factures_a_valider (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sha256 TEXT NOT NULL UNIQUE,
            fournisseur TEXT NOT NULL,
            fournisseur_normalise TEXT NOT NULL,
            numero_facture TEXT NOT NULL,
            date_facture TEXT NOT NULL,
            type TEXT NOT NULL,
            montant_ht REAL NOT NULL,
            montant_tva_total REAL NOT NULL,
            montant_ttc REAL NOT NULL,
            ventilation_json TEXT NOT NULL DEFAULT '[]',
            source TEXT NOT NULL,
            fichier_source TEXT NOT NULL,
            motifs_json TEXT NOT NULL DEFAULT '[]'
        );
        INSERT INTO factures (
            sha256, fournisseur, fournisseur_normalise, numero_facture,
            date_facture, type, montant_ht, montant_tva_total, montant_ttc,
            ventilation_json, source, fichier_source
        ) VALUES (
            'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa',
            'ACME', 'ACME', 'F-1', '2026-01-15', 'FACTURE', 100, 20, 120,
            '[]', 'test', 'f.pdf'
        );
        """
    )
    connexion.commit()
    connexion.close()

    base = BaseFactures(chemin)
    enregistree = base.toutes_les_factures()[0]
    assert enregistree.destinataire == ""
    assert enregistree.iban == ""
    assert base.identites_fournisseur("ACME") == {
        "destinataire": set(),
        "siren": set(),
        "numero_tva": set(),
        "iban": set(),
    }


def test_pipeline_memorise_puis_envoie_a_valider_si_identite_change(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    premier = _traiter(chemins, monkeypatch, _facture("F-1"), "f1.pdf")
    assert premier.a_valider == []
    base = BaseFactures(chemins.base_db)
    assert base.compter() == 1
    assert base.compter_a_valider() == 0

    changee = _facture(
        "F-2",
        destinataire="AUTRE SOCIETE SARL",
        siren="999888777",
        numero_tva="FR99988877701",
        iban="FR7699998888777766665555444",
    )
    second = _traiter(chemins, monkeypatch, changee, "f2.pdf")
    assert second.a_valider == ["f2.pdf"]
    assert base.compter() == 1
    assert base.compter_a_valider() == 1
    en_attente = base.factures_a_valider()[0]
    assert en_attente.destinataire == "AUTRE SOCIETE SARL"
    assert en_attente.iban == "FR7699998888777766665555444"
    assert any("Destinataire inhabituel" in m for m in en_attente.motifs)
    assert any("SIREN inhabituel" in m for m in en_attente.motifs)
    assert any("Numéro de TVA inhabituel" in m for m in en_attente.motifs)
    assert any("IBAN nouveau pour ce fournisseur" in m for m in en_attente.motifs)


def test_validation_accepte_et_memorise_un_iban_nouveau(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    _traiter(chemins, monkeypatch, _facture("F-1"), "f1.pdf")
    nouveau_iban = "FR7699998888777766665555444"
    changee = _facture("F-2", iban=nouveau_iban)
    _traiter(chemins, monkeypatch, changee, "f2.pdf")
    base = BaseFactures(chemins.base_db)
    en_attente = base.factures_a_valider()[0]
    assert any("IBAN nouveau" in m for m in en_attente.motifs)

    ok, _ = validation.valider(chemins, en_attente.id)
    assert ok is True
    assert base.compter() == 2
    assert base.compter_a_valider() == 0
    assert nouveau_iban in base.identites_fournisseur("ACME SARL")["iban"]

    troisieme = _traiter(chemins, monkeypatch, _facture("F-3", iban=nouveau_iban), "f3.pdf")
    assert troisieme.a_valider == []
    assert base.compter() == 3


def test_refus_ne_memorise_pas_l_iban(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    _traiter(chemins, monkeypatch, _facture("F-1"), "f1.pdf")
    iban_refuse = "FR7600000000000000000000000"
    _traiter(chemins, monkeypatch, _facture("F-2", iban=iban_refuse), "f2.pdf")
    base = BaseFactures(chemins.base_db)
    en_attente = base.factures_a_valider()[0]
    ok, _ = validation.refuser(chemins, en_attente.id)
    assert ok is True
    assert iban_refuse not in base.identites_fournisseur("ACME SARL")["iban"]

    bilan = _traiter(chemins, monkeypatch, _facture("F-3", iban=iban_refuse), "f3.pdf")
    assert bilan.a_valider == ["f3.pdf"]
    assert base.compter_a_valider() == 1


def test_correction_identite_puis_validation(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    _traiter(chemins, monkeypatch, _facture("F-1"), "f1.pdf")
    mauvaise = _facture(
        "F-2",
        destinataire="AUTRE SOCIETE",
        siren="999888777",
        numero_tva="FR99988877701",
        iban="FR7699998888777766665555444",
    )
    _traiter(chemins, monkeypatch, mauvaise, "f2.pdf")
    base = BaseFactures(chemins.base_db)
    en_attente = base.factures_a_valider()[0]

    ok, _ = validation.corriger_et_valider(
        chemins,
        en_attente.id,
        "ACME SARL",
        "F-2",
        "15/01/2026",
        "120,00",
        "FACTURE",
        "",
        "",
        "MON ENTREPRISE SAS",
        "123456789",
        "FR12345678901",
        "FR7612345678901234567890123",
    )
    assert ok is True
    assert base.compter() == 2
    facture = base.facture_par_entite("ACME SARL", "F-2", "FACTURE")
    assert facture is not None
    assert facture.destinataire == "MON ENTREPRISE SAS"
    assert facture.siren == "123456789"
    assert facture.numero_tva == "FR12345678901"
    assert facture.iban == "FR7612345678901234567890123"
