"""Fixtures communes aux tests unitaires."""

from __future__ import annotations

from pathlib import Path

import pytest

from src import (
    chiffrement_sauvegarde,
    doublons,
    gmail_fetcher,
    outlook_fetcher,
    relances,
    sauvegarde,
    trousseau,
    verrou,
)
from src.config import Chemins
from src.database import BaseFactures
from src.extractor import FactureExtraite, LigneTVA


@pytest.fixture(autouse=True)
def cle_sauvegarde_isolee(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Aucune cle de test ne doit etre ecrite dans le vrai dossier config."""
    monkeypatch.setattr(
        chiffrement_sauvegarde, "CLE", tmp_path / "cle_sauvegarde-test.bin"
    )


@pytest.fixture(autouse=True)
def trousseau_isole(monkeypatch: pytest.MonkeyPatch) -> None:
    """Aucun test ne doit ecrire dans le vrai trousseau du systeme."""
    monkeypatch.setattr(
        trousseau,
        "trousseau_par_defaut",
        lambda: trousseau.Trousseau(backend=None),
    )


@pytest.fixture(autouse=True)
def isolement_production(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Le verrou, les sauvegardes et les paires ecartees restent dans tmp_path."""
    monkeypatch.setattr(verrou, "DATA_DIR", tmp_path / "data")
    monkeypatch.setattr(sauvegarde, "SAUVEGARDES_DIR", tmp_path / "sauvegardes")
    monkeypatch.setattr(doublons, "CONFIG_DIR", tmp_path / "config")
    monkeypatch.setattr(
        doublons, "FICHIER_ECARTES", tmp_path / "config" / "doublons_ecartes.json"
    )
    config_sauvegarde = tmp_path / "config-sauvegarde"
    config_sauvegarde.mkdir()
    (config_sauvegarde / "fournisseurs.json").write_text("{}", encoding="utf-8")
    (config_sauvegarde / "dernier_tri_auto.json").write_text("{}", encoding="utf-8")
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", config_sauvegarde)
    monkeypatch.setattr(relances, "CONFIG_DIR", tmp_path / "config-relances")
    monkeypatch.setattr(
        relances,
        "FICHIER_ECARTES",
        tmp_path / "config-relances" / "relances_ecartees.json",
    )
    monkeypatch.setattr(outlook_fetcher, "CONFIG_DIR", tmp_path / "config-outlook")
    monkeypatch.setattr(
        outlook_fetcher,
        "FICHIER_DOSSIERS",
        tmp_path / "config-outlook" / "outlook_dossiers.json",
    )
    monkeypatch.setattr(outlook_fetcher, "DATA_DIR", tmp_path / "data")
    monkeypatch.setattr(
        outlook_fetcher, "OUTLOOK_JETON", tmp_path / "data" / "outlook_token.json"
    )
    monkeypatch.setattr(
        outlook_fetcher, "FICHIER_VUS", tmp_path / "data" / "outlook_vus.json"
    )
    monkeypatch.setattr(
        gmail_fetcher, "FICHIER_VUS", tmp_path / "data" / "gmail_vus.json"
    )


@pytest.fixture
def chemins(tmp_path: Path) -> Chemins:
    """Arborescence de travail isolee, sans donnees reelles."""
    valeurs = Chemins(
        entree=tmp_path / "entree",
        archives=tmp_path / "archives",
        suivi_xlsx=tmp_path / "data" / "suivi.xlsx",
        tva_xlsx=tmp_path / "data" / "tva.xlsx",
        base_db=tmp_path / "data" / "factures.db",
        a_verifier=tmp_path / "a_verifier",
        doublons=tmp_path / "doublons",
        ecartes=tmp_path / "ecartes",
        comptable=tmp_path / "comptable",
        sauvegardes=tmp_path / "sauvegardes",
        verrou=tmp_path / "data" / ".operations.lock",
    )
    valeurs.creer()
    return valeurs


@pytest.fixture
def facture() -> FactureExtraite:
    return FactureExtraite(
        type_document="facture",
        fournisseur_brut="ACME SARL",
        numero_facture="F-2026-001",
        date_facture="2026-01-15",
        montant_ht=100.0,
        ventilation_tva=[LigneTVA(taux=20.0, base_ht=100.0, montant_tva=20.0)],
        montant_tva_total=20.0,
        montant_ttc=120.0,
        est_un_avoir=False,
    )


@pytest.fixture
def avoir() -> FactureExtraite:
    return FactureExtraite(
        type_document="avoir",
        fournisseur_brut="ACME SARL",
        numero_facture="AV-2026-001",
        date_facture="2026-02-15",
        montant_ht=-50.0,
        ventilation_tva=[LigneTVA(taux=20.0, base_ht=-50.0, montant_tva=-10.0)],
        montant_tva_total=-10.0,
        montant_ttc=-60.0,
        est_un_avoir=True,
    )


@pytest.fixture
def base(chemins: Chemins) -> BaseFactures:
    return BaseFactures(chemins.base_db)
