"""Test de non-regression du lot temoin de 12 factures.

Le test passe par le vrai pipeline, dans l'arborescence isolee de la fixture
``chemins``. Il verifie la TVA, le TTC et les ecritures exportees :

- 12 PDF Factur-X synthetiques, dont un avoir rattache a sa facture
  d'origine, un exonere, un taux a 2,1 % et trois factures multi-taux ;
- les montants bruts et nets, les bases et la TVA par taux ;
- le suivi Excel, le tableau de TVA et les fichiers FEC / CSV ;
- l'equilibre debit / credit et les comptes 445660 a 445663 ;
- l'archivage des 12 PDF, sans quarantaine ni doublon.

Aucune facture reelle n'est lue ni ecrite.
"""

from __future__ import annotations

import csv
from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import load_workbook
from pypdf import PdfWriter

from src import export_comptable, normalisation, pipeline
from src.config import Chemins
from src.database import BaseFactures

COMPTES = {20.0: "445660", 10.0: "445661", 5.5: "445662", 2.1: "445663"}

TOTAL_HT_BRUT = 4273.49
TOTAL_TVA_BRUT = 623.80
TOTAL_TTC_BRUT = 4897.29
TOTAL_HT_NET = 4073.49
TOTAL_TVA_NET = 583.80
TOTAL_TTC_NET = 4657.29

COLONNES_CSV = [
    "Journal",
    "Date",
    "Numero",
    "Compte",
    "Libelle du compte",
    "Compte auxiliaire",
    "Libelle",
    "Debit",
    "Credit",
]

TVA_NETTE = {20.0: 434.70, 10.0: 125.00, 5.5: 22.00, 2.1: 2.10, 0.0: 0.00}
BASE_NETTE = {20.0: 2173.50, 10.0: 1249.99, 5.5: 400.00, 2.1: 100.00, 0.0: 150.00}

FACTURES = [
    {
        "fournisseur": "ALPHA SAS",
        "numero": "F-2026-001",
        "date": "2026-01-10",
        "type_code": "380",
        "lignes": [(1000.00, 20.0, 200.00)],
        "ht": 1000.00,
        "tva": 200.00,
        "ttc": 1200.00,
    },
    {
        "fournisseur": "BETA SARL",
        "numero": "F-2026-002",
        "date": "2026-01-15",
        "type_code": "380",
        "lignes": [(500.00, 10.0, 50.00)],
        "ht": 500.00,
        "tva": 50.00,
        "ttc": 550.00,
    },
    {
        "fournisseur": "GAMMA SAS",
        "numero": "F-2026-003",
        "date": "2026-02-01",
        "type_code": "380",
        "lignes": [(200.00, 5.5, 11.00)],
        "ht": 200.00,
        "tva": 11.00,
        "ttc": 211.00,
    },
    {
        "fournisseur": "DELTA SAS",
        "numero": "F-2026-004",
        "date": "2026-02-10",
        "type_code": "380",
        "lignes": [(100.00, 2.1, 2.10)],
        "ht": 100.00,
        "tva": 2.10,
        "ttc": 102.10,
    },
    {
        "fournisseur": "EPSILON SAS",
        "numero": "F-2026-005",
        "date": "2026-03-01",
        "type_code": "380",
        "lignes": [(150.00, 0.0, 0.00)],
        "ht": 150.00,
        "tva": 0.00,
        "ttc": 150.00,
    },
    {
        "fournisseur": "ZETA SAS",
        "numero": "F-2026-006",
        "date": "2026-03-15",
        "type_code": "380",
        "lignes": [(600.00, 20.0, 120.00), (400.00, 10.0, 40.00)],
        "ht": 1000.00,
        "tva": 160.00,
        "ttc": 1160.00,
    },
    {
        "fournisseur": "ETA SAS",
        "numero": "F-2026-007",
        "date": "2026-04-01",
        "type_code": "380",
        "lignes": [(300.00, 20.0, 60.00), (200.00, 5.5, 11.00)],
        "ht": 500.00,
        "tva": 71.00,
        "ttc": 571.00,
    },
    {
        "fournisseur": "THETA SAS",
        "numero": "F-2026-008",
        "date": "2026-04-15",
        "type_code": "380",
        "lignes": [(0.05, 20.0, 0.01)],
        "ht": 0.05,
        "tva": 0.01,
        "ttc": 0.06,
    },
    {
        "fournisseur": "IOTA SAS",
        "numero": "F-2026-009",
        "date": "2026-05-01",
        "type_code": "380",
        "lignes": [(123.45, 20.0, 24.69)],
        "ht": 123.45,
        "tva": 24.69,
        "ttc": 148.14,
    },
    {
        "fournisseur": "KAPPA SAS",
        "numero": "F-2026-010",
        "date": "2026-05-15",
        "type_code": "380",
        "lignes": [(99.99, 10.0, 10.00)],
        "ht": 99.99,
        "tva": 10.00,
        "ttc": 109.99,
    },
    {
        "fournisseur": "ALPHA SAS",
        "numero": "AV-2026-011",
        "date": "2026-06-01",
        "type_code": "381",
        "facture_origine": "F-2026-001",
        "lignes": [(100.00, 20.0, 20.00)],
        "ht": 100.00,
        "tva": 20.00,
        "ttc": 120.00,
    },
    {
        "fournisseur": "LAMBDA SAS",
        "numero": "F-2026-012",
        "date": "2026-06-15",
        "type_code": "380",
        "lignes": [(250.00, 20.0, 50.00), (250.00, 10.0, 25.00)],
        "ht": 500.00,
        "tva": 75.00,
        "ttc": 575.00,
    },
]


def _montant(valeur: float) -> str:
    return f"{valeur:.2f}"


def _xml_facturx(donnees: dict) -> str:
    taxes = "\n".join(
        f"""      <ram:ApplicableTradeTax>
        <ram:BasisAmount>{_montant(base)}</ram:BasisAmount>
        <ram:RateApplicablePercent>{taux:g}</ram:RateApplicablePercent>
        <ram:CalculatedAmount>{_montant(tva)}</ram:CalculatedAmount>
      </ram:ApplicableTradeTax>"""
        for base, taux, tva in donnees["lignes"]
    )
    reference = ""
    if donnees.get("facture_origine"):
        reference = (
            "<ram:InvoiceReferencedDocument>"
            f"<ram:IssuerAssignedID>{donnees['facture_origine']}</ram:IssuerAssignedID>"
            "</ram:InvoiceReferencedDocument>"
        )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<rsm:CrossIndustryInvoice xmlns:rsm="urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100"
    xmlns:ram="urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100"
    xmlns:udt="urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100">
  <rsm:ExchangedDocument>
    <ram:ID>{donnees["numero"]}</ram:ID>
    <ram:TypeCode>{donnees["type_code"]}</ram:TypeCode>
    <ram:IssueDateTime>
      <udt:DateTimeString format="102">{donnees["date"].replace("-", "")}</udt:DateTimeString>
    </ram:IssueDateTime>
  </rsm:ExchangedDocument>
  <rsm:SupplyChainTradeTransaction>
    <ram:ApplicableHeaderTradeAgreement>
      <ram:SellerTradeParty>
        <ram:Name>{donnees["fournisseur"]}</ram:Name>
      </ram:SellerTradeParty>
      {reference}
    </ram:ApplicableHeaderTradeAgreement>
    <ram:ApplicableHeaderTradeSettlement>
{taxes}
      <ram:SpecifiedTradeSettlementHeaderMonetarySummation>
        <ram:TaxBasisTotalAmount>{_montant(donnees["ht"])}</ram:TaxBasisTotalAmount>
        <ram:TaxTotalAmount>{_montant(donnees["tva"])}</ram:TaxTotalAmount>
        <ram:GrandTotalAmount>{_montant(donnees["ttc"])}</ram:GrandTotalAmount>
      </ram:SpecifiedTradeSettlementHeaderMonetarySummation>
    </ram:ApplicableHeaderTradeSettlement>
  </rsm:SupplyChainTradeTransaction>
</rsm:CrossIndustryInvoice>
"""


def _creer_pdf(chemin: Path, donnees: dict) -> None:
    chemin.parent.mkdir(parents=True, exist_ok=True)
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    redacteur.add_attachment("factur-x.xml", _xml_facturx(donnees).encode("utf-8"))
    with chemin.open("wb") as flux:
        redacteur.write(flux)


def _nombre(texte: str) -> float:
    return float(texte.replace(",", ".")) if texte else 0.0


def _est_avoir(donnees: dict) -> bool:
    return donnees["type_code"] == "381"


def _type_attendu(donnees: dict) -> str:
    return "AVOIR" if _est_avoir(donnees) else "FACTURE"


def _signe(donnees: dict) -> float:
    return -1.0 if _est_avoir(donnees) else 1.0


def _ligne_unique(
    groupe: list[tuple[str, float, float]], compte: str
) -> tuple[str, float, float]:
    lignes = [ligne for ligne in groupe if ligne[0] == compte]
    assert len(lignes) == 1
    return lignes[0]


@pytest.fixture
def fournisseurs_isoles(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """Ne lit jamais la table d'alias reelle pendant le lot temoin."""
    config = tmp_path / "fournisseurs.json"
    config.write_text("{}", encoding="utf-8")
    monkeypatch.setattr(normalisation, "FICHIER_FOURNISSEURS", config)
    normalisation._charger_table.cache_clear()
    yield
    normalisation._charger_table.cache_clear()


def _verifier_base(chemins: Chemins) -> None:
    factures = BaseFactures(chemins.base_db).toutes_les_factures()
    assert len(factures) == 12
    par_numero = {facture.numero_facture: facture for facture in factures}

    for donnees in FACTURES:
        facture = par_numero[donnees["numero"]]
        assert facture.type == _type_attendu(donnees)
        assert facture.date_facture == donnees["date"]
        assert facture.montant_ht == pytest.approx(donnees["ht"], abs=1e-6)
        assert facture.montant_tva_total == pytest.approx(donnees["tva"], abs=1e-6)
        assert facture.montant_ttc == pytest.approx(donnees["ttc"], abs=1e-6)
        assert len(facture.ventilation) == len(donnees["lignes"])
        assert sum(float(ligne["base_ht"]) for ligne in facture.ventilation) == pytest.approx(
            donnees["ht"], abs=1e-6
        )
        assert sum(
            float(ligne["montant_tva"]) for ligne in facture.ventilation
        ) == pytest.approx(donnees["tva"], abs=1e-6)
        for ligne in facture.ventilation:
            taux = round(float(ligne["taux"]), 2)
            base = float(ligne["base_ht"])
            tva = float(ligne["montant_tva"])
            assert base * taux / 100.0 == pytest.approx(tva, abs=0.001)

    assert sum(facture.montant_ht for facture in factures) == pytest.approx(
        TOTAL_HT_BRUT, abs=1e-6
    )
    assert sum(facture.montant_tva_total for facture in factures) == pytest.approx(
        TOTAL_TVA_BRUT, abs=1e-6
    )
    assert sum(facture.montant_ttc for facture in factures) == pytest.approx(
        TOTAL_TTC_BRUT, abs=1e-6
    )
    avoir = par_numero["AV-2026-011"]
    assert avoir.facture_origine_id == par_numero["F-2026-001"].id


def _verifier_suivi(chemins: Chemins) -> None:
    classeur = load_workbook(chemins.suivi_xlsx)
    feuille = classeur["Suivi factures"]
    lignes = [
        ligne
        for ligne in feuille.iter_rows(min_row=2, max_col=8, values_only=True)
        if ligne[0] and ligne[0] != "TOTAL"
    ]
    assert len(lignes) == 12
    dates = [ligne[0] for ligne in lignes]
    assert all(isinstance(valeur, (date, datetime)) for valeur in dates)
    assert dates == sorted(dates)

    par_numero = {ligne[2]: ligne for ligne in lignes}
    for donnees in FACTURES:
        ligne = par_numero[donnees["numero"]]
        signe = _signe(donnees)
        assert ligne[3] == _type_attendu(donnees)
        assert float(ligne[4]) == pytest.approx(signe * donnees["ht"], abs=1e-6)
        assert float(ligne[5]) == pytest.approx(signe * donnees["tva"], abs=1e-6)
        assert float(ligne[6]) == pytest.approx(signe * donnees["ttc"], abs=1e-6)

    assert sum(float(ligne[4]) for ligne in lignes) == pytest.approx(
        TOTAL_HT_NET, abs=1e-6
    )
    assert sum(float(ligne[5]) for ligne in lignes) == pytest.approx(
        TOTAL_TVA_NET, abs=1e-6
    )
    assert sum(float(ligne[6]) for ligne in lignes) == pytest.approx(
        TOTAL_TTC_NET, abs=1e-6
    )
    assert feuille.cell(row=14, column=5).value == "=SUM(E2:E13)"
    assert feuille.cell(row=14, column=6).value == "=SUM(F2:F13)"
    assert feuille.cell(row=14, column=7).value == "=SUM(G2:G13)"


def _verifier_tva(chemins: Chemins) -> None:
    classeur = load_workbook(chemins.tva_xlsx)
    assert "Detail" in classeur.sheetnames
    feuille = classeur["Detail"]
    lignes = [
        ligne
        for ligne in feuille.iter_rows(min_row=2, max_col=5, values_only=True)
        if ligne[0]
    ]
    assert len(lignes) == 15

    totaux_tva: dict[float, float] = {}
    totaux_base: dict[float, float] = {}
    for _mois, _fournisseur, taux, base, tva in lignes:
        taux = round(float(taux), 2)
        totaux_tva[taux] = round(totaux_tva.get(taux, 0.0) + float(tva), 2)
        totaux_base[taux] = round(totaux_base.get(taux, 0.0) + float(base), 2)

    for taux, attendu in TVA_NETTE.items():
        assert totaux_tva.get(taux, 0.0) == pytest.approx(attendu, abs=1e-6)
    for taux, attendu in BASE_NETTE.items():
        assert totaux_base.get(taux, 0.0) == pytest.approx(attendu, abs=1e-6)
    assert sum(totaux_tva.values()) == pytest.approx(TOTAL_TVA_NET, abs=1e-6)
    assert sum(totaux_base.values()) == pytest.approx(TOTAL_HT_NET, abs=1e-6)

    calcul = classeur["Calcul TVA"]
    entetes = [cellule.value for cellule in calcul[1]]
    assert "Base 2.1 %" in entetes
    assert "TVA 2.1 %" in entetes
    formules = [
        cellule.value
        for ligne in calcul.iter_rows(min_row=2)
        for cellule in ligne
        if isinstance(cellule.value, str) and cellule.value.startswith("=SUMIFS(")
    ]
    assert len(formules) == 60
    assert any('"2.1"' in formule for formule in formules)


def _verifier_pieces(pieces: dict[str, list[tuple[str, float, float]]]) -> None:
    assert set(pieces) == {donnees["numero"] for donnees in FACTURES}

    for donnees in FACTURES:
        groupe = pieces[donnees["numero"]]
        nb_tva = sum(1 for _base, _taux, tva in donnees["lignes"] if tva != 0)
        assert len(groupe) == 2 + nb_tva
        avoir = _est_avoir(donnees)

        _compte, debit, credit = _ligne_unique(groupe, "606300")
        assert (credit if avoir else debit) == pytest.approx(donnees["ht"], abs=1e-6)
        assert (debit if avoir else credit) == pytest.approx(0.0, abs=1e-6)

        for _base, taux, tva in donnees["lignes"]:
            if tva == 0:
                continue
            _compte, debit, credit = _ligne_unique(groupe, COMPTES[round(taux, 2)])
            assert (credit if avoir else debit) == pytest.approx(tva, abs=1e-6)

        _compte, debit, credit = _ligne_unique(groupe, "401000")
        assert (debit if avoir else credit) == pytest.approx(donnees["ttc"], abs=1e-6)

    toutes = [ligne for groupe in pieces.values() for ligne in groupe]
    assert sum(debit for _compte, debit, _credit in toutes) == pytest.approx(
        TOTAL_TTC_BRUT, abs=1e-6
    )
    assert sum(credit for _compte, _debit, credit in toutes) == pytest.approx(
        TOTAL_TTC_BRUT, abs=1e-6
    )
    assert sum(
        debit - credit for compte, debit, credit in toutes if compte == "606300"
    ) == pytest.approx(TOTAL_HT_NET, abs=1e-6)
    assert sum(
        debit - credit for compte, debit, credit in toutes if compte.startswith("44566")
    ) == pytest.approx(TOTAL_TVA_NET, abs=1e-6)
    assert sum(
        credit - debit for compte, debit, credit in toutes if compte == "401000"
    ) == pytest.approx(TOTAL_TTC_NET, abs=1e-6)


def _verifier_export(chemins: Chemins) -> None:
    comptable = chemins.comptable
    for nom in (
        "ecritures_fec.txt",
        "ecritures.csv",
        "LISEZ-MOI.txt",
        "suivi_factures.xlsx",
        "calcul_tva.xlsx",
    ):
        assert (comptable / nom).is_file()

    with (comptable / "ecritures_fec.txt").open(encoding="utf-8", newline="") as flux:
        lecteur = csv.reader(flux, delimiter="\t")
        entete = next(lecteur)
        lignes = list(lecteur)
    assert entete == export_comptable.COLONNES_FEC
    assert len(lignes) == 38

    pieces: dict[str, list[tuple[str, float, float]]] = {}
    for ligne in lignes:
        pieces.setdefault(ligne[8], []).append(
            (ligne[4], _nombre(ligne[11]), _nombre(ligne[12]))
        )
    _verifier_pieces(pieces)

    with (comptable / "ecritures.csv").open(encoding="utf-8-sig", newline="") as flux:
        lecteur = csv.reader(flux, delimiter=";")
        entete_csv = next(lecteur)
        lignes_csv = list(lecteur)
    assert entete_csv == COLONNES_CSV
    assert len(lignes_csv) == 38
    libelles = {
        f"{facture.fournisseur} {facture.numero_facture}": facture.numero_facture
        for facture in BaseFactures(chemins.base_db).toutes_les_factures()
    }
    pieces_csv: dict[str, list[tuple[str, float, float]]] = {}
    for ligne in lignes_csv:
        numero = libelles.get(ligne[6])
        assert numero is not None
        pieces_csv.setdefault(numero, []).append(
            (ligne[3], _nombre(ligne[7]), _nombre(ligne[8]))
        )
    _verifier_pieces(pieces_csv)

    lisez_moi = (comptable / "LISEZ-MOI.txt").read_text(encoding="utf-8")
    assert "12 facture(s)" in lisez_moi
    assert len(list((comptable / "factures").rglob("*.pdf"))) == len(FACTURES)

    resultat = export_comptable.preparer(
        BaseFactures(chemins.base_db), chemins, strict=True
    )
    assert resultat["ok"] is True
    assert resultat["factures"] == len(FACTURES)
    assert resultat["ecritures"] == 38
    assert resultat["pdf"] == len(FACTURES)
    assert resultat["equilibre"] is True
    assert resultat["avertissements"] == []


@pytest.mark.integration
def test_lot_temoin_12_factures(
    chemins: Chemins, fournisseurs_isoles: None
) -> None:
    """Le lot de reference doit rester conforme apres chaque modification."""
    for index, donnees in enumerate(FACTURES, start=1):
        _creer_pdf(chemins.entree / f"{index:02d}_{donnees['numero']}.pdf", donnees)

    bilan = pipeline.executer(
        avec_gmail=False,
        avec_outlook=False,
        avec_ia=False,
        chemins=chemins,
    )

    assert bilan.erreurs == []
    assert bilan.avertissements == []
    assert bilan.a_verifier == []
    assert bilan.doublons == []
    assert bilan.ecartes == []
    assert len(bilan.archives) == len(FACTURES)
    assert not list(chemins.entree.glob("*.pdf"))
    assert not list(chemins.a_verifier.glob("*.pdf"))
    assert not list(chemins.doublons.glob("*.pdf"))
    assert len(list(chemins.archives.rglob("*.pdf"))) == len(FACTURES)

    _verifier_base(chemins)
    _verifier_suivi(chemins)
    _verifier_tva(chemins)
    _verifier_export(chemins)
