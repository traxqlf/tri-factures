"""Tests de l'import d'un tableau Excel deja tenu par l'utilisateur."""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import Workbook

from src import export_comptable, import_excel
from src.database import BaseFactures, DoublonDetecte


def _classeur(
    chemin: Path,
    lignes: list[list[object]],
    *,
    titre: str | None = None,
) -> Path:
    classeur = Workbook()
    feuille = classeur.active
    if titre:
        feuille.append([titre])
    for ligne in lignes:
        feuille.append(ligne)
    classeur.save(chemin)
    classeur.close()
    return chemin


def _entete() -> list[str]:
    return ["Date", "Fournisseur", "N°", "HT", "TVA", "TTC"]


# ---------------------------------------------------------------------------
# Normalisation des colonnes
# ---------------------------------------------------------------------------


def test_normaliser_intitule() -> None:
    assert import_excel._normaliser_intitule("N° de Facture") == " n de facture "
    assert import_excel._normaliser_intitule("Montant HT (€)") == " montant ht "
    assert import_excel._normaliser_intitule(None) == "  "
    assert import_excel._role_colonne("N°") == "numero"
    assert import_excel._role_colonne("Date de facture") == "date"
    assert import_excel._role_colonne("Fournisseur / vendeur") == "fournisseur"
    assert import_excel._role_colonne("Montant TTC") == "ttc"
    assert import_excel._role_colonne("Total HT") == "ht"
    assert import_excel._role_colonne("Montant TVA") == "tva"
    assert import_excel._role_colonne("Prix") == "montant"
    assert import_excel._role_colonne("Type de document") == "type"
    assert import_excel._role_colonne("Devise") == "devise"
    assert import_excel._role_colonne("Currency") == "devise"
    assert import_excel._role_colonne("Date d'échéance") is None
    assert import_excel._role_colonne("Date de paiement") is None
    assert import_excel._role_colonne("Commentaire") is None
    assert import_excel._role_colonne("") is None


def test_cle_texte() -> None:
    assert import_excel._cle_texte("FA-2023/001") == "FA2023001"
    assert import_excel._cle_texte("fa 2023 001") == "FA2023001"
    assert import_excel._cle_texte("É-42") == "E42"
    assert import_excel._cle_texte(None) == ""


# ---------------------------------------------------------------------------
# Montants et dates
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("valeur", "attendu"),
    [
        (12, 12.0),
        (12.5, 12.5),
        ("1 234,56 €", 1234.56),
        ("1.234,56", 1234.56),
        ("1,234.56", 1234.56),
        ("12,00", 12.0),
        ("(12,00)", -12.0),
        ("12,00-", -12.0),
        ("50 %", 50.0),
        ("", None),
        ("inconnu", None),
        (None, None),
        (True, None),
    ],
)
def test_montant(valeur: object, attendu: float | None) -> None:
    assert import_excel._montant(valeur) == attendu


def test_date_iso() -> None:
    assert import_excel._date_iso(datetime(2026, 11, 5, 10, 0)) == "2026-11-05"
    assert import_excel._date_iso(date(2026, 11, 5)) == "2026-11-05"
    assert import_excel._date_iso(45000) == "2023-03-15"
    assert import_excel._date_iso(19000) is None
    assert import_excel._date_iso(90000) is None
    assert import_excel._date_iso("2026-11-05") == "2026-11-05"
    assert import_excel._date_iso("05/11/2026") == "2026-11-05"
    assert import_excel._date_iso("05-11-26") == "2026-11-05"
    assert import_excel._date_iso("31/02/2026") is None
    assert import_excel._date_iso("") is None
    assert import_excel._date_iso("pas une date") is None
    assert import_excel._date_iso(True) is None


def test_date_en_lettres() -> None:
    assert import_excel._date_en_lettres("5 novembre 2026") == "2026-11-05"
    assert import_excel._date_en_lettres("Facture du 5 novembre 2026") == "2026-11-05"
    assert import_excel._date_en_lettres("novembre 2026") == "2026-11-01"
    assert import_excel._date_en_lettres("5 novembre") is None
    assert import_excel._date_en_lettres("32 novembre 2026") is None
    assert import_excel._date_en_lettres("5 decembre 2026") == "2026-12-05"


def test_ligne_de_total() -> None:
    assert import_excel._est_une_ligne_de_total("TOTAL", "", None)
    assert import_excel._est_une_ligne_de_total("Sous-total", "", None)
    assert import_excel._est_une_ligne_de_total("TOTAUX", "", None)
    assert import_excel._est_une_ligne_de_total("", "", None)
    assert not import_excel._est_une_ligne_de_total("ACME", "F-1", "2026-11-05")
    assert not import_excel._est_une_ligne_de_total("", "", "2026-11-05")


def test_ventilation() -> None:
    assert import_excel._ventilation(0, 0) == []
    assert import_excel._ventilation(-10, -2) == []
    assert import_excel._ventilation(100, 0)[0].taux == 0.0
    vingt = import_excel._ventilation(100, 20)
    assert [(ligne.taux, ligne.base_ht, ligne.montant_tva) for ligne in vingt] == [
        (20.0, 100.0, 20.0)
    ]
    cinq = import_excel._ventilation(100, 5.5)
    assert cinq[0].taux == 5.5
    inhabituel = import_excel._ventilation(100, 8.5)
    assert inhabituel[0].taux == 8.5


# ---------------------------------------------------------------------------
# En-tête, lignes et factures
# ---------------------------------------------------------------------------


def test_trouver_entete(tmp_path: Path) -> None:
    fichier = _classeur(
        tmp_path / "entete.xlsx",
        [
            ["Rapport fournisseurs"],
            [],
            _entete(),
        ],
    )
    classeur = import_excel.load_workbook(fichier, data_only=True)
    feuille = classeur.active
    entete = import_excel._trouver_entete(feuille)
    assert entete is not None
    assert entete[0] == 3
    assert entete[1]["date"] == 1
    assert entete[1]["fournisseur"] == 2
    assert entete[1]["numero"] == 3
    classeur.close()

    sans_date = _classeur(tmp_path / "sans_date.xlsx", [["Fournisseur", "TTC"]])
    classeur = import_excel.load_workbook(sans_date, data_only=True)
    assert import_excel._trouver_entete(classeur.active) is None
    classeur.close()

    sans_montant = _classeur(tmp_path / "sans_montant.xlsx", [["Date", "Fournisseur"]])
    classeur = import_excel.load_workbook(sans_montant, data_only=True)
    assert import_excel._trouver_entete(classeur.active) is None
    classeur.close()


def test_trouver_entete_ignore_echeance(tmp_path: Path) -> None:
    fichier = _classeur(
        tmp_path / "echeance.xlsx",
        [["Date d'échéance", "Date", "Fournisseur", "TTC"]],
    )
    classeur = import_excel.load_workbook(fichier, data_only=True)
    entete = import_excel._trouver_entete(classeur.active)
    assert entete is not None
    assert entete[1]["date"] == 2
    classeur.close()


def test_lire_lignes(tmp_path: Path) -> None:
    fichier = _classeur(
        tmp_path / "lignes.xlsx",
        [
            _entete(),
            ["2026-01-15", "ACME", "F-1", 100, 20, 120],
            [None, None, None, None, None, None],
            ["Total", "", "", 100, 20, 120],
            ["", "Sans date", "F-2", 100, 20, 120],
            ["2026-01-16", "Devis SARL", "D-1", 10, 2, 12],
            ["2026-01-17", "Sans TTC", "F-3", 50, 10, None],
            ["2026-01-18", "Sans HT", "F-4", None, 10, 60],
            ["2026-01-19", "Sans TVA", "F-5", 60, None, 60],
            ["2026-01-20", "Sans montant", "F-6", None, None, None],
            ["2026-01-21", 123, 42.0, 10, 2, 12],
            ["2026-01-22", "Avoir SAS", "A-1", -10, -2, -12],
            ["2026-01-23", "Credit SARL", "A-2", 10, 2, 12],
        ],
    )
    classeur = import_excel.load_workbook(fichier, data_only=True)
    feuille = classeur.active
    entete = import_excel._trouver_entete(feuille)
    assert entete is not None
    lignes, sans_date = import_excel._lire_lignes(feuille, entete)
    classeur.close()

    assert sans_date == 1
    assert len(lignes) == 8
    assert lignes[0] == {
        "fournisseur": "ACME",
        "numero": "F-1",
        "date": "2026-01-15",
        "ht": 100.0,
        "tva": 20.0,
        "ttc": 120.0,
        "avoir": False,
    }
    par_numero = {ligne["numero"]: ligne for ligne in lignes}
    assert par_numero["F-3"]["ttc"] == 60.0
    assert par_numero["F-4"]["ht"] == 50.0
    assert par_numero["F-5"]["tva"] == 0.0
    assert par_numero["42"]["fournisseur"] == "123"
    assert par_numero["A-1"]["avoir"] is True
    assert par_numero["A-2"]["avoir"] is False


def test_taux_sans_compte() -> None:
    assert import_excel._taux_sans_compte(import_excel._ventilation(100, 20)) == []
    assert import_excel._taux_sans_compte(import_excel._ventilation(100, 2.1)) == []
    assert import_excel._taux_sans_compte(import_excel._ventilation(100, 0)) == []
    assert import_excel._taux_sans_compte(import_excel._ventilation(100, 8.5)) == [8.5]
    # Petits montants arrondis au centime : le taux avec compte est retrouve.
    assert import_excel._ventilation(0.50, 0.03)[0].taux == 5.5
    assert import_excel._ventilation(1.01, 0.06)[0].taux == 5.5
    assert import_excel._ventilation(19.95, 0.42)[0].taux == 2.1
    assert import_excel._taux_sans_compte(import_excel._ventilation(0.50, 0.03)) == []
    assert import_excel._taux_sans_compte(import_excel._ventilation(19.95, 0.42)) == []


def test_facture_empreinte_et_numero_de_secours() -> None:
    ligne = {
        "fournisseur": "ACME SARL",
        "numero": "F-1",
        "date": "2026-01-15",
        "ht": 100.0,
        "tva": 20.0,
        "ttc": 120.0,
        "avoir": False,
    }
    facture = import_excel._facture(ligne)
    assert facture.fournisseur_brut == "ACME SARL"
    assert facture.numero_facture == "F-1"
    assert facture.montant_ttc == 120.0
    assert facture.ventilation_tva[0].taux == 20.0

    premiere = import_excel._empreinte("ACME", ligne)
    seconde = import_excel._empreinte("ACME", ligne)
    autre = import_excel._empreinte("ACME", {**ligne, "ttc": 121.0})
    assert premiere == seconde
    assert premiere != autre

    sans_numero = import_excel._numero_de_secours(
        {"date": "2026-01-15", "ttc": 120.0}
    )
    assert sans_numero == "2026-01-15 (sans numéro, 120.00 EUR)"


# ---------------------------------------------------------------------------
# Import complet
# ---------------------------------------------------------------------------


def test_importer_tableau_simple(tmp_path: Path, base: BaseFactures) -> None:
    fichier = _classeur(
        tmp_path / "factures.xlsx",
        [
            _entete(),
            ["2026-01-15", "ACME", "F-1", 100, 20, 120],
            ["2026-01-16", "ACME", "F-2", 50, 10, 60],
        ],
    )
    bilan = import_excel.importer(fichier, base)
    assert bilan["fichier"] == "factures.xlsx"
    assert bilan["lues"] == 2
    assert bilan["ajoutees"] == 2
    assert base.compter() == 2

    second = import_excel.importer(fichier, base)
    assert second["ajoutees"] == 0
    assert second["deja_presentes"] == 2
    assert base.compter() == 2


def test_importer_lignes_sans_numero_et_doublons(tmp_path: Path, base: BaseFactures) -> None:
    fichier = _classeur(
        tmp_path / "sans_numero.xlsx",
        [
            _entete(),
            ["2026-01-15", "ACME", "", 100, 20, 120],
            ["2026-01-15", "ACME", "", 100, 20, 120],
        ],
    )
    bilan = import_excel.importer(fichier, base)
    assert bilan["lues"] == 2
    assert bilan["ajoutees"] == 1
    assert bilan["deja_presentes"] == 1
    factures = base.toutes_les_factures()
    assert factures[0].numero_facture.startswith("2026-01-15 (sans numéro")


def test_importer_ne_confond_pas_deux_entites_juridiques(
    tmp_path: Path, base: BaseFactures
) -> None:
    fichier = _classeur(
        tmp_path / "entites.xlsx",
        [
            _entete(),
            ["2026-01-15", "ACME SAS", "F-1", 100, 20, 120],
            ["2026-01-15", "ACME SARL", "F-1", 100, 20, 120],
        ],
    )
    bilan = import_excel.importer(fichier, base)
    assert bilan["lues"] == 2
    assert bilan["ajoutees"] == 2
    assert bilan["deja_presentes"] == 0
    assert base.compter() == 2


def test_importer_ligne_deja_en_base(tmp_path: Path, base: BaseFactures) -> None:
    fichier = _classeur(
        tmp_path / "existante.xlsx",
        [_entete(), ["2026-01-15", "ACME", "F-1", 100, 20, 120]],
    )
    assert import_excel.importer(fichier, base)["ajoutees"] == 1
    autre = _classeur(
        tmp_path / "meme_cle.xlsx",
        [_entete(), ["2026-01-15", "ACME SARL", "f 1", 100, 20, 120]],
    )
    bilan = import_excel.importer(autre, base)
    assert bilan["ajoutees"] == 0
    assert bilan["deja_presentes"] == 1


def test_importer_lignes_ignorees(tmp_path: Path, base: BaseFactures) -> None:
    fichier = _classeur(
        tmp_path / "ignorees.xlsx",
        [
            ["Date", "Fournisseur", "N°", "HT", "TVA", "TTC", "Type"],
            ["", "Sans date", "F-1", 100, 20, 120, "facture"],
            ["2026-01-15", "Devis SARL", "D-1", 10, 2, 12, "devis"],
            ["2026-01-16", "Sans montant", "F-2", None, None, None, "facture"],
        ],
    )
    bilan = import_excel.importer(fichier, base)
    assert bilan["lues"] == 0
    assert bilan["ajoutees"] == 0
    assert bilan["ignorees"] == 1
    assert bilan["erreur"]


def test_importer_erreur_fichier(tmp_path: Path, base: BaseFactures) -> None:
    fichier = tmp_path / "illisible.xlsx"
    fichier.write_text("pas un classeur", encoding="utf-8")
    bilan = import_excel.importer(fichier, base)
    assert bilan["ajoutees"] == 0
    assert "pas pu être lu" in bilan["erreur"]


def test_importer_erreur_enregistrement(
    tmp_path: Path, base: BaseFactures, monkeypatch: pytest.MonkeyPatch
) -> None:
    fichier = _classeur(
        tmp_path / "erreur.xlsx",
        [_entete(), ["2026-01-15", "ACME", "F-1", 100, 20, 120]],
    )
    monkeypatch.setattr(
        base, "enregistrer", lambda *_a, **_k: (_ for _ in ()).throw(RuntimeError("panne"))
    )
    bilan = import_excel.importer(fichier, base)
    assert bilan["ajoutees"] == 0
    assert bilan["ignorees"] == 1


def test_importer_refuse_taux_sans_compte_et_importe_le_rest(
    tmp_path: Path, base: BaseFactures
) -> None:
    fichier = _classeur(
        tmp_path / "taux.xlsx",
        [
            _entete(),
            ["2026-01-15", "ACME", "F-1", 100, 20, 120],
            ["2026-01-16", "HOTEL", "F-2", 100, 8.5, 108.5],
            ["2026-01-17", "PRESSE", "F-3", 100, 2.1, 102.1],
        ],
    )
    bilan = import_excel.importer(fichier, base)
    assert bilan["lues"] == 3
    assert bilan["ajoutees"] == 2
    assert bilan["refusees"] == 1
    assert bilan["ignorees"] == 0
    assert bilan["taux_refuses"] == [8.5]
    assert bilan["motifs_refuses"] == [
        "Taux de TVA 8.5 % sans compte comptable : "
        "vérifiez le taux ou ajoutez son compte."
    ]
    assert base.compter() == 2
    factures = base.toutes_les_factures()
    assert {facture.numero_facture for facture in factures} == {"F-1", "F-3"}
    # Les factures importees passent l'export comptable, 2,1 % compris.
    lignes = export_comptable.ecritures_des_factures(factures)
    assert len(lignes) == 6
    assert any(ligne.compte == "445663" for ligne in lignes)

    # Reimport : les lignes deja en base sont des doublons, pas des refus.
    second = import_excel.importer(fichier, base)
    assert second["lues"] == 3
    assert second["ajoutees"] == 0
    assert second["deja_presentes"] == 2
    assert second["refusees"] == 1
    assert base.compter() == 2


def test_importer_taux_sans_compte_seul(tmp_path: Path, base: BaseFactures) -> None:
    fichier = _classeur(
        tmp_path / "huit_et_demi.xlsx",
        [_entete(), ["2026-01-15", "HOTEL", "F-1", 100, 8.5, 108.5]],
    )
    bilan = import_excel.importer(fichier, base)
    assert bilan["lues"] == 1
    assert bilan["ajoutees"] == 0
    assert bilan["refusees"] == 1
    assert bilan["ignorees"] == 0
    assert bilan["taux_refuses"] == [8.5]
    assert bilan["erreur"] == ""
    assert base.compter() == 0


def test_devise_lue_depuis_le_tableau() -> None:
    assert import_excel._devise("") == "EUR"
    assert import_excel._devise("€") == "EUR"
    assert import_excel._devise("euros") == "EUR"
    assert import_excel._devise("£") == "GBP"
    assert import_excel._devise("livre sterling") == "GBP"
    assert import_excel._devise("$") == "USD"
    assert import_excel._devise("USD") == "USD"
    assert import_excel._devise("CHF") == "CHF"
    assert import_excel._devise("franc suisse") == "CHF"
    assert import_excel._devise("FRANCS SUISSES") == "CHF"
    assert import_excel._devise("Dollar US") == "USD"
    assert import_excel._devise("CAD") == "CAD"


def test_importer_refuse_devise_et_montants_incoherents(
    tmp_path: Path, base: BaseFactures
) -> None:
    fichier = _classeur(
        tmp_path / "controles.xlsx",
        [
            ["Date", "Fournisseur", "N°", "HT", "TVA", "TTC", "Devise"],
            ["2026-01-15", "ACME", "F-1", 100, 20, 120, "EUR"],
            ["2026-01-16", "ACME", "F-2", 100, 20, 130, "EUR"],
            ["2026-01-17", "LONDON", "F-3", 100, 20, 120, "GBP"],
        ],
    )
    bilan = import_excel.importer(fichier, base)
    assert bilan["lues"] == 3
    assert bilan["ajoutees"] == 1
    assert bilan["refusees"] == 2
    motifs = " ; ".join(bilan["motifs_refuses"]).lower()
    assert "devise" in motifs
    assert any(
        "devise" not in motif.lower() for motif in bilan["motifs_refuses"]
    )
    assert base.compter() == 1
    facture = base.toutes_les_factures()[0]
    assert facture.numero_facture == "F-1"
    # Les lignes refusees ne bloquent pas l'export comptable.
    lignes = export_comptable.ecritures_des_factures(base.toutes_les_factures())
    assert len(lignes) == 3


def test_importer_avoir_et_facture_du_meme_numero(
    tmp_path: Path, base: BaseFactures
) -> None:
    fichier = _classeur(
        tmp_path / "avoir.xlsx",
        [
            ["Date", "Fournisseur", "N°", "HT", "TVA", "TTC", "Type"],
            ["2026-01-15", "ACME", "F-1", 100, 20, 120, "facture"],
            ["2026-01-16", "ACME", "F-1", 50, 10, 60, "avoir"],
        ],
    )
    bilan = import_excel.importer(fichier, base)
    assert bilan["lues"] == 2
    assert bilan["ajoutees"] == 2
    assert bilan["deja_presentes"] == 0
    assert base.compter() == 2
    assert {facture.type for facture in base.toutes_les_factures()} == {
        "FACTURE",
        "AVOIR",
    }


def test_importer_accepte_arrondis_et_tva_zero(tmp_path: Path, base: BaseFactures) -> None:
    fichier = _classeur(
        tmp_path / "arrondis.xlsx",
        [
            _entete(),
            ["2026-01-15", "BOULANGERIE", "F-1", 0.50, 0.03, 0.53],
            ["2026-01-16", "PRESSE", "F-2", 19.95, 0.42, 20.37],
            ["2026-01-17", "EXONERE", "F-3", 100, 0, 100],
        ],
    )
    bilan = import_excel.importer(fichier, base)
    assert bilan["lues"] == 3
    assert bilan["ajoutees"] == 3
    assert bilan["refusees"] == 0
    factures = base.toutes_les_factures()
    taux = sorted(
        float(ligne["taux"])
        for facture in factures
        for ligne in facture.ventilation
    )
    assert taux == [0.0, 2.1, 5.5]
    lignes = export_comptable.ecritures_des_factures(factures)
    assert len(lignes) == 8


def test_importer_doublon_detecte(
    tmp_path: Path, base: BaseFactures, monkeypatch: pytest.MonkeyPatch
) -> None:
    fichier = _classeur(
        tmp_path / "doublon.xlsx",
        [_entete(), ["2026-01-15", "ACME", "F-1", 100, 20, 120]],
    )
    monkeypatch.setattr(
        base,
        "enregistrer",
        lambda *_a, **_k: (_ for _ in ()).throw(DoublonDetecte("deja vu")),
    )
    bilan = import_excel.importer(fichier, base)
    assert bilan["ajoutees"] == 0
    assert bilan["deja_presentes"] == 1
