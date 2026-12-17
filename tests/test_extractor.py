"""Tests de l'extracteur de factures, sans reseau ni donnees reelles."""

from __future__ import annotations

import json
import sys
import types
from pathlib import Path

import pytest
from pydantic import ValidationError
from pypdf import PdfWriter

from src import extractor
from src.extractor import FactureExtraite, LigneTVA


def _facture(**kwargs: object) -> FactureExtraite:
    valeurs: dict[str, object] = {
        "fournisseur_brut": "ACME SARL",
        "numero_facture": "F-001",
        "date_facture": "2026-01-15",
        "montant_ht": 100.0,
        "montant_tva_total": 20.0,
        "montant_ttc": 120.0,
        "est_un_avoir": False,
    }
    valeurs.update(kwargs)
    return FactureExtraite(**valeurs)  # type: ignore[arg-type]


def _xml_cii(
    *,
    numero: str = "F-001",
    date: str = "20260115",
    type_code: str = "380",
    fournisseur: str = "ACME SARL",
    taxe: str = "<ram:ApplicableTradeTax><ram:BasisAmount>100.00</ram:BasisAmount><ram:RateApplicablePercent>20</ram:RateApplicablePercent><ram:CalculatedAmount>20.00</ram:CalculatedAmount></ram:ApplicableTradeTax>",
    totaux: bool = True,
    settlement: bool = True,
    document: bool = True,
    seller: bool = True,
    reference: str = "",
) -> bytes:
    doc = ""
    if document:
        doc = f"""<rsm:ExchangedDocument><ram:ID>{numero}</ram:ID>
        <ram:TypeCode>{type_code}</ram:TypeCode>
        <ram:IssueDateTime><udt:DateTimeString format="102">{date}</udt:DateTimeString></ram:IssueDateTime>
        </rsm:ExchangedDocument>"""
    vendeur = (
        f"<ram:SellerTradeParty><ram:Name>{fournisseur}</ram:Name></ram:SellerTradeParty>"
        if seller
        else ""
    )
    reference_xml = (
        "<ram:InvoiceReferencedDocument>"
        f"<ram:IssuerAssignedID>{reference}</ram:IssuerAssignedID>"
        "</ram:InvoiceReferencedDocument>"
        if reference
        else ""
    )
    totals = ""
    if totaux:
        totals = """<ram:SpecifiedTradeSettlementHeaderMonetarySummation>
        <ram:TaxBasisTotalAmount>100.00</ram:TaxBasisTotalAmount>
        <ram:TaxTotalAmount>20.00</ram:TaxTotalAmount>
        <ram:GrandTotalAmount>120.00</ram:GrandTotalAmount>
        </ram:SpecifiedTradeSettlementHeaderMonetarySummation>"""
    reglement = (
        f"<ram:ApplicableHeaderTradeSettlement>{taxe}{totals}</ram:ApplicableHeaderTradeSettlement>"
        if settlement
        else ""
    )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<rsm:CrossIndustryInvoice xmlns:rsm="urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100"
 xmlns:ram="urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100"
 xmlns:udt="urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100">
{doc}
<rsm:SupplyChainTradeTransaction>
 <ram:ApplicableHeaderTradeAgreement>{vendeur}{reference_xml}</ram:ApplicableHeaderTradeAgreement>
 {reglement}
</rsm:SupplyChainTradeTransaction>
</rsm:CrossIndustryInvoice>""".encode()


def _xml_ubl(
    *,
    root: str = "Invoice",
    numero: str = "U-001",
    date: str = "2026-02-01",
    fournisseur: str = "UBL SAS",
    sous_total: bool = True,
    total: bool = True,
    reference: str = "",
) -> bytes:
    billing = (
        "<BillingReference><InvoiceDocumentReference>"
        f"<ID>{reference}</ID>"
        "</InvoiceDocumentReference></BillingReference>"
        if reference
        else ""
    )
    taxes = ""
    if sous_total:
        taxes = """<TaxTotal><TaxAmount>20.00</TaxAmount>
        <TaxSubtotal><TaxableAmount>100.00</TaxableAmount><TaxAmount>20.00</TaxAmount><Percent>20</Percent></TaxSubtotal>
        </TaxTotal>"""
    totals = (
        """<LegalMonetaryTotal><TaxExclusiveAmount>100.00</TaxExclusiveAmount>
        <PayableAmount>120.00</PayableAmount></LegalMonetaryTotal>"""
        if total
        else ""
    )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<{root} xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2">
<ID>{numero}</ID><IssueDate>{date}</IssueDate>
<AccountingSupplierParty><Party><PartyName><Name>{fournisseur}</Name></PartyName></Party></AccountingSupplierParty>
{billing}{taxes}{totals}
</{root}>""".encode()


def _pdf_avec_xml(chemin: Path, xml: bytes, nom: str = "factur-x.xml") -> Path:
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    redacteur.add_attachment(nom, xml)
    with chemin.open("wb") as flux:
        redacteur.write(flux)
    return chemin


# ---------------------------------------------------------------------------
# Validateurs et conversions
# ---------------------------------------------------------------------------


def test_vers_float_et_nettoyage() -> None:
    assert extractor._vers_float("1 234,56 EUR") == 1234.56
    assert extractor._vers_float("1.234,56") == 1234.56
    assert extractor._vers_float("1,234.56") == 1234.56
    assert extractor._vers_float("  42 € ") == 42.0
    assert extractor._vers_float(7) == 7.0
    assert extractor._vers_float(7.5) == 7.5
    with pytest.raises(ValueError):
        extractor._vers_float("")
    with pytest.raises(ValueError):
        extractor._vers_float("pas un montant")
    with pytest.raises(ValueError):
        extractor._vers_float(float("nan"))
    with pytest.raises(ValueError):
        extractor._vers_float(float("inf"))
    with pytest.raises(ValueError):
        extractor._vers_float(True)


def test_normaliser_date() -> None:
    assert extractor._normaliser_date("2026-01-15") == "2026-01-15"
    assert extractor._normaliser_date("20260115") == "2026-01-15"
    assert extractor._normaliser_date("15/01/2026") == "2026-01-15"
    assert extractor._normaliser_date("15-01-2026") == "2026-01-15"
    assert extractor._normaliser_date("15.01.2026") == "2026-01-15"
    assert extractor._normaliser_date("2026/01/15") == "2026-01-15"
    assert extractor._normaliser_date("  ") is None
    assert extractor._normaliser_date("31/02/2026") is None
    assert extractor._normaliser_date("inconnue") is None


def test_facture_normalise_type_dates_et_espaces() -> None:
    facture = _facture(
        type_document="DEVIS PROFORMA",
        fournisseur_brut="  ACME   SARL ",
        numero_facture="  F-1 ",
        date_facture="15/01/2026",
    )
    assert facture.type_document == "devis"
    assert facture.fournisseur_brut == "ACME SARL"
    assert facture.numero_facture == "F-1"
    assert facture.date_facture == "2026-01-15"
    for texte, attendu in {
        "avoir": "avoir",
        "credit note": "avoir",
        "invoice": "facture",
        "quotation": "devis",
        "bon de livraison": "bon_de_livraison",
        "delivery": "bon_de_livraison",
        "inconnu": "autre",
        "": "facture",
    }.items():
        assert _facture(type_document=texte).type_document == attendu


def test_facture_proforma_est_un_devis_et_devise_normalisee() -> None:
    for texte in ("Facture proforma", "facture pro forma", "PROFORMA", "Facture PROFORMA"):
        assert _facture(type_document=texte).type_document == "devis"
    assert _facture(type_document="facture").type_document == "facture"

    assert _facture(devise="EUR").devise == "EUR"
    assert _facture(devise="euros").devise == "EUR"
    assert _facture(devise="€").devise == "EUR"
    assert _facture(devise="").devise == "EUR"
    assert _facture(devise="GBP").devise == "GBP"
    assert _facture(devise="£").devise == "GBP"
    assert _facture(devise="livre sterling").devise == "GBP"
    assert _facture(devise="USD").devise == "USD"
    assert _facture(devise="$").devise == "USD"
    assert _facture(devise="CHF").devise == "CHF"
    assert _facture(devise="franc suisse").devise == "CHF"
    assert _facture(devise="FRANCS SUISSES").devise == "CHF"
    assert _facture(devise="Dollar US").devise == "USD"
    assert _facture(devise="CAD").devise == "CAD"
    assert _facture(autoliquidation=True).autoliquidation is True
    assert _facture().autoliquidation is False


def test_facture_avoir_et_montants_absolus() -> None:
    facture = _facture(
        type_document="avoir",
        montant_ht=-100,
        montant_tva_total=-20,
        montant_ttc=-120,
        ventilation_tva=[LigneTVA(taux=20, base_ht=-100, montant_tva=-20)],
        est_un_avoir=False,
    )
    assert facture.est_un_avoir is True
    assert facture.montant_ht == 100
    assert facture.montant_tva_total == 20
    assert facture.montant_ttc == 120
    assert facture.ventilation_tva[0].base_ht == 100
    avec_reference = _facture(
        type_document="avoir", numero_facture_origine="  F-2025-010  "
    )
    assert avec_reference.numero_facture_origine == "F-2025-010"
    assert "numero_facture_origine" in FactureExtraite.model_json_schema()["properties"]


def test_facture_invalide() -> None:
    with pytest.raises(ValidationError):
        _facture(date_facture="31/02/2026")
    with pytest.raises(ValidationError):
        _facture(montant_ht=float("nan"))
    with pytest.raises(ValidationError):
        _facture(ventilation_tva=[LigneTVA(taux=20, base_ht=float("inf"), montant_tva=1)])
    assert _facture(est_un_avoir=False).est_un_avoir is False


def test_parseurs_xml_simples() -> None:
    import xml.etree.ElementTree as ET

    racine = ET.fromstring("<A xmlns='x'><B>un</B><B>deux</B></A>")
    assert extractor._local("{x}B") == "B"
    assert extractor._local("B") == "B"
    assert len(extractor._enfants(racine, "B")) == 2
    assert len(extractor._descendants(racine, "B")) == 2
    assert extractor._premier_texte(racine, "B") == "un"
    assert extractor._premier_texte(None, "B") == ""
    assert extractor._premier_texte(racine, "Absent") == ""


# ---------------------------------------------------------------------------
# CII et UBL
# ---------------------------------------------------------------------------


def test_cii_complet() -> None:
    facture = extractor.extraire_depuis_xml(_xml_cii())
    assert facture is not None
    assert facture.fournisseur_brut == "ACME SARL"
    assert facture.numero_facture == "F-001"
    assert facture.date_facture == "2026-01-15"
    assert facture.montant_ht == 100.0
    assert facture.montant_tva_total == 20.0
    assert facture.montant_ttc == 120.0
    assert facture.ventilation_tva[0].taux == 20.0


def test_cii_avoir_et_sans_ventilation() -> None:
    avoir = extractor.extraire_depuis_xml(_xml_cii(type_code="381", taxe="", date="20260201"))
    assert avoir is not None
    assert avoir.est_un_avoir is True
    assert avoir.type_document == "avoir"
    assert avoir.ventilation_tva[0].base_ht == 100.0

    simple = extractor.extraire_depuis_xml(_xml_cii(taxe=""))
    assert simple is not None
    assert simple.ventilation_tva[0].montant_tva == 20.0
    assert simple.numero_facture_origine == ""


def test_cii_avoir_lit_facture_origine() -> None:
    avoir = extractor.extraire_depuis_xml(
        _xml_cii(type_code="381", reference=" F-2025-010 ")
    )
    assert avoir is not None
    assert avoir.est_un_avoir is True
    assert avoir.numero_facture_origine == "F-2025-010"


def test_cii_et_ubl_lisent_devise_et_autoliquidation() -> None:
    cii = _xml_cii().replace(
        b"<ram:ApplicableHeaderTradeSettlement>",
        b"<ram:ApplicableHeaderTradeSettlement>"
        b"<ram:InvoiceCurrencyCode>GBP</ram:InvoiceCurrencyCode>",
    )
    cii = cii.replace(
        b"<ram:RateApplicablePercent>",
        b"<ram:CategoryCode>AE</ram:CategoryCode><ram:RateApplicablePercent>",
    )
    facture = extractor.extraire_depuis_xml(cii)
    assert facture is not None
    assert facture.devise == "GBP"
    assert facture.autoliquidation is True

    ubl = _xml_ubl().replace(
        b"<ID>U-001</ID>", b"<ID>U-001</ID><DocumentCurrencyCode>USD</DocumentCurrencyCode>"
    ).replace(
        b"<TaxSubtotal>",
        b"<TaxSubtotal><TaxCategory><ID>AE</ID></TaxCategory>",
    )
    facture_ubl = extractor.extraire_depuis_xml(ubl)
    assert facture_ubl is not None
    assert facture_ubl.devise == "USD"
    assert facture_ubl.autoliquidation is True
    assert extractor.extraire_depuis_xml(_xml_ubl()).devise == "EUR"


def test_cii_incomplets_et_valeurs_invalides() -> None:
    assert extractor.extraire_depuis_xml(_xml_cii(document=False)) is None
    assert extractor.extraire_depuis_xml(_xml_cii(settlement=False)) is None
    assert extractor.extraire_depuis_xml(_xml_cii(date="pas une date")) is None
    assert extractor.extraire_depuis_xml(_xml_cii(seller=False)) is not None
    invalide = extractor.extraire_depuis_xml(
        _xml_cii(
            taxe="<ram:ApplicableTradeTax><ram:BasisAmount>x</ram:BasisAmount><ram:RateApplicablePercent>y</ram:RateApplicablePercent><ram:CalculatedAmount>z</ram:CalculatedAmount></ram:ApplicableTradeTax>"
        )
    )
    assert invalide is not None
    assert invalide.ventilation_tva[0].taux == 0.0


def test_extraction_xml_inconnu_et_illisible() -> None:
    assert extractor.extraire_depuis_xml(b"<Autre/>") is None
    assert extractor.extraire_depuis_xml(b"<pas du xml") is None


def test_ubl_facture_et_avoir() -> None:
    facture = extractor.extraire_depuis_xml(_xml_ubl())
    assert facture is not None
    assert facture.fournisseur_brut == "UBL SAS"
    assert facture.numero_facture == "U-001"
    assert facture.montant_ttc == 120.0
    assert facture.ventilation_tva[0].taux == 20.0

    avoir = extractor.extraire_depuis_xml(_xml_ubl(root="CreditNote"))
    assert avoir is not None
    assert avoir.est_un_avoir is True
    assert avoir.numero_facture_origine == ""


def test_ubl_avoir_lit_facture_origine() -> None:
    avoir = extractor.extraire_depuis_xml(
        _xml_ubl(root="CreditNote", reference="U-2025-001")
    )
    assert avoir is not None
    assert avoir.est_un_avoir is True
    assert avoir.numero_facture_origine == "U-2025-001"


def test_ubl_sans_detail_et_totaux() -> None:
    simple = extractor.extraire_depuis_xml(_xml_ubl(sous_total=False))
    assert simple is not None
    assert simple.ventilation_tva[0].base_ht == 100.0
    assert simple.ventilation_tva[0].montant_tva == 0.0

    sans_total = extractor.extraire_depuis_xml(_xml_ubl(total=False))
    assert sans_total is not None
    assert sans_total.montant_ttc == 120.0


# ---------------------------------------------------------------------------
# Lecture des PDF
# ---------------------------------------------------------------------------


def test_lire_xml_dans_pdf(tmp_path: Path) -> None:
    pdf = _pdf_avec_xml(tmp_path / "facture.pdf", _xml_cii())
    assert extractor.lire_xml_facturx(pdf) is not None
    assert b"CrossIndustryInvoice" in (extractor.lire_xml_facturx(pdf) or b"")
    assert extractor.lire_xml_facturx(tmp_path / "absent.pdf") is None


def test_lire_xml_attachement_ignore_ou_invalide(tmp_path: Path) -> None:
    autre = _pdf_avec_xml(tmp_path / "autre.pdf", b"<xml/>", nom="piece.bin")
    assert extractor.lire_xml_facturx(autre) is None
    invalide = _pdf_avec_xml(tmp_path / "invalide.pdf", b"pas du xml")
    assert extractor.lire_xml_facturx(invalide) is None


# ---------------------------------------------------------------------------
# Orchestration et IA simulee
# ---------------------------------------------------------------------------


def test_extraire_facture_facturx_et_sans_ia(tmp_path: Path) -> None:
    pdf = _pdf_avec_xml(tmp_path / "facture.pdf", _xml_cii())
    donnees, source = extractor.extraire_facture(pdf, utiliser_ia=False)
    assert source == "Factur-X"
    assert donnees is not None
    assert donnees.numero_facture == "F-001"

    casse = _pdf_avec_xml(tmp_path / "casse.pdf", b"<CrossIndustryInvoice/>")
    donnees, source = extractor.extraire_facture(casse, utiliser_ia=False)
    assert donnees is None
    assert source == "Aucune"


def test_extraire_facture_ia_choix(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    pdf = tmp_path / "facture.pdf"
    pdf.write_bytes(b"%PDF-1.4 sans xml")
    monkeypatch.setattr(extractor, "lire_xml_facturx", lambda _chemin: None)
    monkeypatch.setattr(extractor, "extraire_avec_gemini", lambda *_a, **_k: _facture())
    donnees, source = extractor.extraire_facture(pdf, utiliser_ia=True)
    assert source == "IA Gemini"
    assert donnees is not None

    monkeypatch.setattr(extractor, "extraire_avec_claude", lambda *_a, **_k: _facture())
    donnees, source = extractor.extraire_facture(
        pdf, utiliser_ia=True, fournisseur_ia="claude"
    )
    assert source == "IA Claude"
    assert donnees is not None

    monkeypatch.setattr(extractor, "extraire_avec_claude", lambda *_a, **_k: None)
    assert extractor.extraire_facture(pdf, fournisseur_ia="claude") == (None, "Aucune")


def test_helpers_gemini() -> None:
    assert extractor._est_erreur_passagere(RuntimeError("429 quota"))
    assert extractor._est_erreur_passagere(RuntimeError("503 unavailable"))
    assert not extractor._est_erreur_passagere(RuntimeError("401 refuse"))
    assert extractor._est_surcharge_gemini(RuntimeError("503 UNAVAILABLE"))
    assert extractor._est_surcharge_gemini(RuntimeError("504 DEADLINE_EXCEEDED"))
    assert not extractor._est_surcharge_gemini(RuntimeError("429 RESOURCE_EXHAUSTED"))
    assert not extractor._est_surcharge_gemini(RuntimeError("request 15034 en erreur"))
    assert extractor._delai_avant_reessai(
        RuntimeError("503 UNAVAILABLE"), 1, (2.0, 4.0), True
    ) == 0.0
    assert extractor._delai_avant_reessai(
        RuntimeError("429 quota"), 1, (2.0, 4.0), True
    ) == 2.0
    assert extractor._delai_avant_reessai(
        RuntimeError("503 UNAVAILABLE"), 2, (2.0, 4.0), False
    ) == 4.0
    assert extractor._refuse_le_thinking(RuntimeError("400 invalid argument"))
    assert extractor._refuse_le_thinking(RuntimeError("thinking not supported"))
    assert not extractor._refuse_le_thinking(RuntimeError("500"))
    assert extractor._modele_disparu(RuntimeError("404 NOT_FOUND"))
    assert extractor._modele_disparu(RuntimeError("model no longer available"))
    assert not extractor._modele_disparu(RuntimeError("503"))
    assert extractor._version_modele("gemini-3.5-flash-lite") == (3, 5)
    assert extractor._version_modele("modele-inconnu") == (0,)
    assert extractor._extraire_json('texte {"a": 1} fin') == '{"a": 1}'
    with pytest.raises(ValueError):
        extractor._extraire_json("sans json")


def test_modeles_disponibles_et_repli(monkeypatch: pytest.MonkeyPatch) -> None:
    class Modele:
        def __init__(self, nom: str) -> None:
            self.name = nom

    class Modeles:
        def list(self) -> list[Modele]:
            return [Modele("models/gemini-3.5-flash"), Modele("models/gemini-3.5-flash-lite")]

    class Client:
        models = Modeles()

    extractor._modeles_vus = None
    extractor._correspondance_modeles.clear()
    noms = extractor._modeles_disponibles(Client())
    assert "gemini-3.5-flash" in noms
    assert extractor._modeles_disponibles(Client()) == noms
    assert extractor._resoudre_modele(Client(), "gemini-3.5-flash") == "gemini-3.5-flash"
    assert extractor._resoudre_modele(Client(), "gemini-inconnu") == "gemini-3.5-flash-lite"

    class ModelesEnPanne:
        def list(self) -> list[object]:
            raise OSError("reseau")

    class ClientEnPanne:
        models = ModelesEnPanne()

    extractor._modeles_vus = None
    assert extractor._modeles_disponibles(ClientEnPanne()) == []
    replis = extractor._modeles_de_repli(Client(), "gemini-3.5-flash")
    assert replis


def test_construire_config_et_pause(monkeypatch: pytest.MonkeyPatch) -> None:
    class Thinking:
        def __init__(self, **kwargs: object) -> None:
            self.kwargs = kwargs

    class Config:
        def __init__(self, **kwargs: object) -> None:
            self.kwargs = kwargs

    faux_types = types.SimpleNamespace(ThinkingConfig=Thinking, GenerateContentConfig=Config)
    monkeypatch.setattr(extractor, "_sans_thinking", False)
    config = extractor._construire_config(faux_types)
    assert config.kwargs["temperature"] == 0.0

    monkeypatch.setattr(extractor, "_sans_thinking", True)
    assert "thinking_config" not in extractor._construire_config(faux_types).kwargs

    monkeypatch.setattr(extractor, "_dernier_appel", 0.0)
    monkeypatch.setattr(extractor, "PAUSE_API_SECONDES", 1.0)
    monkeypatch.setattr(extractor.time, "monotonic", lambda: 0.0)
    appels: list[float] = []
    monkeypatch.setattr(extractor.time, "sleep", lambda duree: appels.append(duree))
    extractor._respecter_pause()
    assert appels == []
    monkeypatch.setattr(extractor, "_dernier_appel", 0.5)
    monkeypatch.setattr(extractor.time, "monotonic", lambda: 0.5)
    extractor._respecter_pause()
    assert appels == [1.0]


def test_gemini_simule(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    pdf = tmp_path / "facture.pdf"
    pdf.write_bytes(b"%PDF-1.4")

    monkeypatch.setattr(extractor, "charger_env", lambda: None)
    monkeypatch.setattr(extractor, "get_gemini_api_key", lambda: "")
    assert extractor.extraire_avec_gemini(pdf) is None

    reponse = types.SimpleNamespace(parsed=_facture())

    class Modeles:
        def list(self) -> list[object]:
            return []

        def generate_content(self, **_kwargs: object) -> object:
            return reponse

    class Client:
        models = Modeles()

        def __init__(self, api_key: str, http_options: object = None) -> None:
            self.api_key = api_key
            self.http_options = http_options

    class Part:
        @staticmethod
        def from_bytes(**_kwargs: object) -> object:
            return object()

    faux_types = types.ModuleType("google.genai")
    faux_types.types = faux_types  # type: ignore[attr-defined]
    faux_types.Part = Part  # type: ignore[attr-defined]
    faux_types.HttpOptions = lambda **kwargs: kwargs  # type: ignore[attr-defined]
    faux_types.ThinkingConfig = lambda **kwargs: kwargs  # type: ignore[attr-defined]
    faux_types.GenerateContentConfig = lambda **kwargs: kwargs  # type: ignore[attr-defined]
    faux_genai = types.ModuleType("google.genai.client")
    faux_genai.Client = Client  # type: ignore[attr-defined]
    faux_google = types.ModuleType("google")
    faux_google.__path__ = []  # type: ignore[attr-defined]
    faux_google.genai = faux_genai
    monkeypatch.setitem(sys.modules, "google", faux_google)
    monkeypatch.setitem(sys.modules, "google.genai", faux_types)
    monkeypatch.setattr(extractor, "get_gemini_api_key", lambda: "cle")
    monkeypatch.setattr(extractor, "_modeles_vus", [])
    monkeypatch.setattr(extractor, "_modeles_inexistants", set())
    monkeypatch.setattr(extractor, "_correspondance_modeles", {})
    monkeypatch.setattr(extractor, "_sans_thinking", True)
    monkeypatch.setattr(extractor, "_respecter_pause", lambda: None)

    donnees = extractor.extraire_avec_gemini(pdf, model="gemini-3.5-flash")
    assert donnees is not None
    assert donnees.numero_facture == "F-001"

    reponse.parsed = None
    reponse.text = json.dumps(
        {
            "type_document": "facture",
            "fournisseur_brut": "ACME",
            "numero_facture": "F-002",
            "date_facture": "2026-01-15",
            "montant_ht": 100,
            "montant_tva_total": 20,
            "montant_ttc": 120,
            "ventilation_tva": [],
            "est_un_avoir": False,
        }
    )
    donnees = extractor.extraire_avec_gemini(pdf, model="gemini-3.5-flash")
    assert donnees is not None
    assert donnees.numero_facture == "F-002"

    reponse.parsed = None
    reponse.text = ""
    assert extractor.extraire_avec_gemini(pdf, model="gemini-3.5-flash") is None


def test_gemini_503_change_de_modele_sans_attente(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    pdf = tmp_path / "facture.pdf"
    pdf.write_bytes(b"%PDF-1.4")
    monkeypatch.setattr(extractor, "charger_env", lambda: None)
    monkeypatch.setattr(extractor, "get_gemini_api_key", lambda: "cle")
    monkeypatch.setattr(extractor, "_modeles_vus", ["gemini-3.8-flash", "gemini-3.7-flash"])
    monkeypatch.setattr(extractor, "_modeles_inexistants", set())
    monkeypatch.setattr(extractor, "_correspondance_modeles", {})
    monkeypatch.setattr(extractor, "_sans_thinking", True)
    monkeypatch.setattr(extractor, "_respecter_pause", lambda: None)
    attentes: list[float] = []
    monkeypatch.setattr(extractor.time, "sleep", lambda duree: attentes.append(duree))
    modeles_appeles: list[str] = []

    class Part:
        @staticmethod
        def from_bytes(**_kwargs: object) -> object:
            return object()

    faux_types = types.ModuleType("google.genai")
    faux_types.types = faux_types  # type: ignore[attr-defined]
    faux_types.Part = Part  # type: ignore[attr-defined]
    faux_types.HttpOptions = lambda **kwargs: kwargs  # type: ignore[attr-defined]
    faux_types.ThinkingConfig = lambda **kwargs: kwargs  # type: ignore[attr-defined]
    faux_types.GenerateContentConfig = lambda **kwargs: kwargs  # type: ignore[attr-defined]

    class Modeles:
        def list(self) -> list[object]:
            return []

        def generate_content(self, **kwargs: object) -> object:
            modeles_appeles.append(str(kwargs["model"]))
            if len(modeles_appeles) == 1:
                raise RuntimeError("503 UNAVAILABLE")
            return types.SimpleNamespace(parsed=_facture())

    class Client:
        models = Modeles()

        def __init__(self, api_key: str, http_options: object = None) -> None:
            pass

    faux_genai = types.ModuleType("google.genai.client")
    faux_genai.Client = Client  # type: ignore[attr-defined]
    faux_google = types.ModuleType("google")
    faux_google.__path__ = []  # type: ignore[attr-defined]
    faux_google.genai = faux_genai
    monkeypatch.setitem(sys.modules, "google", faux_google)
    monkeypatch.setitem(sys.modules, "google.genai", faux_types)

    donnees = extractor.extraire_avec_gemini(pdf, model="gemini-3.8-flash")
    assert donnees is not None
    assert modeles_appeles == ["gemini-3.8-flash", "gemini-3.7-flash"]
    assert attentes == []


def test_gemini_erreurs(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    pdf = tmp_path / "facture.pdf"
    pdf.write_bytes(b"%PDF-1.4")
    monkeypatch.setattr(extractor, "charger_env", lambda: None)
    monkeypatch.setattr(extractor, "get_gemini_api_key", lambda: "cle")
    monkeypatch.setattr(extractor, "_modeles_vus", [])
    monkeypatch.setattr(extractor, "_modeles_inexistants", set())
    monkeypatch.setattr(extractor, "_correspondance_modeles", {})
    monkeypatch.setattr(extractor, "_respecter_pause", lambda: None)

    class Part:
        @staticmethod
        def from_bytes(**_kwargs: object) -> object:
            return object()

    faux_types = types.SimpleNamespace(
        Part=Part,
        HttpOptions=lambda **kwargs: kwargs,
        ThinkingConfig=lambda **kwargs: kwargs,
        GenerateContentConfig=lambda **kwargs: kwargs,
    )
    erreurs = [RuntimeError("404 not_found"), RuntimeError("503 unavailable")]

    class Client:
        models = types.SimpleNamespace(list=lambda: [])

        def __init__(self, api_key: str, http_options: object = None) -> None:
            pass

        def generate_content(self, **_kwargs: object) -> object:
            raise erreurs.pop(0) if erreurs else RuntimeError("fatal")

    faux_google = types.ModuleType("google")
    faux_google.genai = types.SimpleNamespace(Client=Client)
    monkeypatch.setitem(sys.modules, "google", faux_google)
    monkeypatch.setitem(sys.modules, "google.genai", faux_types)
    monkeypatch.setattr(extractor.time, "sleep", lambda _duree: None)
    monkeypatch.setattr(extractor, "_sans_thinking", True)
    assert extractor.extraire_avec_gemini(pdf, model="gemini-3.5-flash") is None


def test_claude_simule(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    pdf = tmp_path / "facture.pdf"
    pdf.write_bytes(b"%PDF-1.4")
    assert extractor.extraire_avec_claude(pdf) is None

    class APIError(Exception):
        pass

    class Messages:
        def create(self, **_kwargs: object) -> object:
            contenu = json.dumps(
                {
                    "type_document": "facture",
                    "fournisseur_brut": "ACME",
                    "numero_facture": "C-1",
                    "date_facture": "2026-01-15",
                    "montant_ht": 100,
                    "montant_tva_total": 20,
                    "montant_ttc": 120,
                    "ventilation_tva": [],
                    "est_un_avoir": False,
                }
            )
            return types.SimpleNamespace(
                content=[types.SimpleNamespace(type="text", text=contenu)]
            )

    class Anthropic:
        def __init__(self, api_key: str) -> None:
            self.messages = Messages()

    faux_anthropic = types.ModuleType("anthropic")
    faux_anthropic.Anthropic = Anthropic  # type: ignore[attr-defined]
    faux_anthropic.APIError = APIError  # type: ignore[attr-defined]
    monkeypatch.setitem(sys.modules, "anthropic", faux_anthropic)
    donnees = extractor.extraire_avec_claude(pdf, cle_api="cle")
    assert donnees is not None
    assert donnees.numero_facture == "C-1"

    class AnthropicErreur(Anthropic):
        def __init__(self, api_key: str) -> None:
            super().__init__(api_key)
            self.messages = types.SimpleNamespace(create=self._echouer)

        def _echouer(self, **_kwargs: object) -> object:
            raise APIError("refus")

    faux_anthropic.Anthropic = AnthropicErreur
    assert extractor.extraire_avec_claude(pdf, cle_api="cle") is None
