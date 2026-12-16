"""Tests des sauvegardes, corrections, relances, doublons et copies Numbers."""

from __future__ import annotations

import base64
import hashlib
import json
import threading
from dataclasses import replace
from datetime import date, timedelta
from pathlib import Path
from types import SimpleNamespace

import pytest
from pypdf import PdfWriter

from src import (
    copies_numbers,
    corrections,
    doublons,
    export_comptable,
    relances,
    sauvegarde,
    tva,
)
from src.config import Chemins
from src.database import BaseFactures, FactureEnBase
from src.extractor import FactureExtraite, LigneTVA


def _chemins(tmp_path: Path) -> Chemins:
    chemins = Chemins(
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
    chemins.creer()
    return chemins


def _facture(
    fournisseur: str = "ACME SARL",
    numero: str = "F-1",
    jour: str = "2026-01-15",
    montant_ttc: float = 120.0,
    type_document: str = "facture",
) -> FactureExtraite:
    ht = montant_ttc / 1.2
    tva = montant_ttc - ht
    return FactureExtraite(
        type_document=type_document,
        fournisseur_brut=fournisseur,
        numero_facture=numero,
        date_facture=jour,
        montant_ht=round(ht, 2),
        ventilation_tva=[LigneTVA(taux=20.0, base_ht=round(ht, 2), montant_tva=round(tva, 2))],
        montant_tva_total=round(tva, 2),
        montant_ttc=montant_ttc,
        est_un_avoir=type_document == "avoir",
    )


def _inserer(base: BaseFactures, facture: FactureExtraite) -> int:
    empreinte = f"sha-{facture.fournisseur_brut}-{facture.numero_facture}".encode().hex()
    return base.enregistrer(facture, empreinte.ljust(64, "0")[:64], "test", "f.pdf")


# ---------------------------------------------------------------------------
# Sauvegardes
# ---------------------------------------------------------------------------


def test_sauvegarde_manifeste_et_etat(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    config = tmp_path / "config"
    config.mkdir()
    (config / "fournisseurs.json").write_text("{}", encoding="utf-8")
    (config / "dernier_tri_auto.json").write_text("{}", encoding="utf-8")
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", config)
    chemins.comptable.mkdir(parents=True)
    (chemins.comptable / "ecritures_fec.txt").write_text("fec", encoding="utf-8")
    (chemins.comptable / "ecritures.csv").write_text("csv", encoding="utf-8")
    chemins.suivi_xlsx.write_text("x", encoding="utf-8")
    chemins.tva_xlsx.write_text("x", encoding="utf-8")
    annulees = chemins.archives.parent / "factures_annulees" / "BIHR"
    annulees.mkdir(parents=True)
    (annulees / "a.pdf").write_bytes(b"pdf")
    base = BaseFactures(chemins.base_db)
    _inserer(base, _facture())

    dossier, copies = sauvegarde.creer(chemins, tmp_path / "sauvegardes")
    assert dossier is not None
    assert copies == 9
    assert (dossier / "MANIFESTE.json").is_file()
    assert (dossier / "factures.db.enc").is_file()
    assert not (dossier / "factures.db").exists()
    assert (dossier / "config" / "fournisseurs.json.enc").is_file()
    assert (dossier / "factures_annulees" / "BIHR" / "a.pdf.enc").is_file()
    valide, raison = sauvegarde.verifier_manifeste(dossier)
    assert valide, raison

    jour, nombre = sauvegarde.derniere(tmp_path / "sauvegardes")
    assert jour == date.today()
    assert nombre == copies + 1
    etat = sauvegarde.etat(tmp_path / "sauvegardes")
    assert etat["sauvegarde_fichiers"] == copies + 1
    assert "Dernière sauvegarde" in str(etat["sauvegarde_texte"])
    assert "Prochaine sauvegarde" in str(etat["sauvegarde_prochaine"])


def test_sauvegarde_copie_externe_sans_cle(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    config = tmp_path / "config"
    config.mkdir()
    (config / "fournisseurs.json").write_text("{}", encoding="utf-8")
    # Une cle posee a cote des reglages ne doit jamais partir dans la copie.
    (config / "cle_sauvegarde.bin").write_bytes(b"k" * 32)
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", config)
    BaseFactures(chemins.base_db)
    destination = tmp_path / "copie-externe"
    destination.mkdir()
    chemins = replace(chemins, copie_sauvegardes=destination)

    dossier, copies = sauvegarde.creer(chemins, tmp_path / "sauvegardes")
    assert dossier is not None
    assert copies >= 2
    # La copie n'est pas faite dans `creer` : elle attend la sortie du verrou.
    assert not (destination / sauvegarde.SOUS_DOSSIER_COPIE).exists()
    source, echec_preparation = sauvegarde.preparer_copie(dossier, chemins)
    assert source is not None
    assert echec_preparation == ""
    try:
        echec = sauvegarde.copier_si_configure(
            source,
            chemins,
            nom_copie=dossier.name,
            racine=tmp_path / "sauvegardes",
        )
    finally:
        sauvegarde.oublier_source_copie(source)
    assert echec == ""
    assert not source.exists()
    copie = destination / sauvegarde.SOUS_DOSSIER_COPIE / dossier.name
    assert (copie / "MANIFESTE.json").is_file()
    assert (copie / "factures.db.enc").is_file()
    assert not (copie / "config" / "cle_sauvegarde.bin").exists()
    valide, raison = sauvegarde.verifier_manifeste(copie)
    assert valide, raison


def test_sauvegarde_copie_externe_absente(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", tmp_path / "config")
    BaseFactures(chemins.base_db)
    chemins = replace(chemins, copie_sauvegardes=tmp_path / "disque-absent")

    dossier, _ = sauvegarde.creer(chemins, tmp_path / "sauvegardes")
    assert dossier is not None
    source, echec_preparation = sauvegarde.preparer_copie(dossier, chemins)
    assert source is not None
    assert echec_preparation == ""
    try:
        echec = sauvegarde.copier_si_configure(
            source,
            chemins,
            nom_copie=dossier.name,
            racine=tmp_path / "sauvegardes",
        )
    finally:
        sauvegarde.oublier_source_copie(source)
    assert "n'existe pas" in echec


def test_sauvegarde_copie_externe_ne_touche_pas_un_dossier_du_meme_nom(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", tmp_path / "config")
    BaseFactures(chemins.base_db)
    destination = tmp_path / "copie-externe"
    personnel = destination / date.today().isoformat()
    personnel.mkdir(parents=True)
    (personnel / "photo.jpg").write_bytes(b"x")
    chemins = replace(chemins, copie_sauvegardes=destination)

    dossier, _ = sauvegarde.creer(chemins, tmp_path / "sauvegardes")
    assert dossier is not None
    source, echec_preparation = sauvegarde.preparer_copie(dossier, chemins)
    assert source is not None
    assert echec_preparation == ""
    try:
        echec = sauvegarde.copier_si_configure(
            source,
            chemins,
            nom_copie=dossier.name,
            racine=tmp_path / "sauvegardes",
        )
    finally:
        sauvegarde.oublier_source_copie(source)
    assert echec == ""
    assert (personnel / "photo.jpg").is_file()
    assert (
        destination
        / sauvegarde.SOUS_DOSSIER_COPIE
        / dossier.name
        / "MANIFESTE.json"
    ).is_file()


def test_sauvegarde_copie_externe_refuse_un_dossier_inconnu(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", tmp_path / "config")
    BaseFactures(chemins.base_db)
    destination = tmp_path / "copie-externe"
    cible = destination / sauvegarde.SOUS_DOSSIER_COPIE / date.today().isoformat()
    cible.mkdir(parents=True)
    (cible / "photo.jpg").write_bytes(b"x")
    chemins = replace(chemins, copie_sauvegardes=destination)

    dossier, _ = sauvegarde.creer(chemins, tmp_path / "sauvegardes")
    assert dossier is not None
    source, echec_preparation = sauvegarde.preparer_copie(dossier, chemins)
    assert source is not None
    assert echec_preparation == ""
    try:
        echec = sauvegarde.copier_si_configure(
            source,
            chemins,
            nom_copie=dossier.name,
            racine=tmp_path / "sauvegardes",
        )
    finally:
        sauvegarde.oublier_source_copie(source)
    assert "n'est pas une sauvegarde" in echec
    assert (cible / "photo.jpg").is_file()


def test_la_copie_utilise_un_instantane_immuable(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", tmp_path / "config")
    BaseFactures(chemins.base_db)
    destination = tmp_path / "copie-externe"
    destination.mkdir()
    chemins = replace(chemins, copie_sauvegardes=destination)

    dossier, _ = sauvegarde.creer(chemins, tmp_path / "sauvegardes")
    assert dossier is not None
    source, echec_preparation = sauvegarde.preparer_copie(dossier, chemins)
    assert source is not None
    assert echec_preparation == ""
    try:
        # Une nouvelle sauvegarde du jour peut remplacer la source : la copie
        # doit rester celle de l'instantane.
        (dossier / "factures.db.enc").unlink()
        echec = sauvegarde.copier_si_configure(
            source,
            chemins,
            nom_copie=dossier.name,
            racine=tmp_path / "sauvegardes",
        )
    finally:
        sauvegarde.oublier_source_copie(source)

    assert echec == ""
    copie = destination / sauvegarde.SOUS_DOSSIER_COPIE / dossier.name
    assert (copie / "factures.db.enc").is_file()
    valide, raison = sauvegarde.verifier_manifeste(copie)
    assert valide, raison


def test_exporter_cle_et_destination_refusee(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    source = tmp_path / "secret.txt"
    source.write_text("x", encoding="utf-8")
    sauvegarde.coffre.chiffrer(source, tmp_path / "secret.enc")
    destination = tmp_path / "cle-copie"
    destination.mkdir()

    cible = sauvegarde.exporter_cle(destination, chemins)
    assert cible.parent == destination
    assert cible.read_bytes() == sauvegarde.coffre.CLE.read_bytes()
    assert (cible.stat().st_mode & 0o777) == 0o600

    premiere = cible.read_bytes()
    sauvegarde.coffre.CLE.write_bytes(b"b" * 32)
    with pytest.raises(sauvegarde.coffre.ErreurChiffrement, match="différente"):
        sauvegarde.exporter_cle(destination, chemins)
    assert cible.read_bytes() == premiere

    sauvegardes = tmp_path / "sauvegardes"
    sauvegardes.mkdir()
    monkeypatch.setattr(sauvegarde, "SAUVEGARDES_DIR", sauvegardes)
    with pytest.raises(ValueError, match="sauvegardes"):
        sauvegarde.verifier_destination_cle(sauvegardes, chemins=chemins)
    with pytest.raises(ValueError, match="séparé"):
        sauvegarde.verifier_destination_cle(
            destination,
            chemins=replace(chemins, copie_sauvegardes=destination),
        )


def test_exporter_cle_sans_cle(tmp_path: Path) -> None:
    dossier = tmp_path / "cle-copie"
    dossier.mkdir()
    with pytest.raises(sauvegarde.coffre.ErreurChiffrement):
        sauvegarde.exporter_cle(dossier)


def test_exporter_cle_depuis_variable(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    cle = bytes(range(32))
    monkeypatch.setenv(
        sauvegarde.coffre.VARIABLE_CLE, base64.b64encode(cle).decode()
    )
    destination = tmp_path / "cle-copie"
    destination.mkdir()

    cible = sauvegarde.exporter_cle(destination)

    assert cible.read_bytes() == cle


def test_la_file_copie_travaille_en_arriere_plan(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", tmp_path / "config")
    BaseFactures(chemins.base_db)
    destination = tmp_path / "copie-externe"
    destination.mkdir()
    chemins = replace(chemins, copie_sauvegardes=destination)
    dossier, _ = sauvegarde.creer(chemins, tmp_path / "sauvegardes")
    assert dossier is not None
    source, echec_preparation = sauvegarde.preparer_copie(dossier, chemins)
    assert source is not None
    assert echec_preparation == ""

    resultats: list[dict[str, object]] = []
    fini = threading.Event()

    def notifier(resultat: dict[str, object]) -> None:
        resultats.append(resultat)
        fini.set()

    sauvegarde.definir_notificateur_copie(notifier)
    try:
        assert sauvegarde.demander_copie(source, chemins, dossier.name)
        assert fini.wait(10.0)
        resultats_file = sauvegarde.attendre_copies()
    finally:
        sauvegarde.definir_notificateur_copie(None)

    assert resultats
    assert resultats_file and resultats_file[0]["ok"] is True
    assert resultats[0]["ok"] is True
    assert "terminée" in str(resultats[0]["message"])
    assert not source.exists()
    assert (
        destination
        / sauvegarde.SOUS_DOSSIER_COPIE
        / dossier.name
        / "MANIFESTE.json"
    ).is_file()


def test_la_file_copie_signale_un_echec(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", tmp_path / "config")
    BaseFactures(chemins.base_db)
    chemins = replace(
        chemins, copie_sauvegardes=tmp_path / "disque-absent"
    )
    dossier, _ = sauvegarde.creer(chemins, tmp_path / "sauvegardes")
    assert dossier is not None
    source, _ = sauvegarde.preparer_copie(dossier, chemins)
    assert source is not None

    resultats: list[dict[str, object]] = []
    fini = threading.Event()

    def notifier(resultat: dict[str, object]) -> None:
        resultats.append(resultat)
        fini.set()

    sauvegarde.definir_notificateur_copie(notifier)
    try:
        assert sauvegarde.demander_copie(source, chemins, dossier.name)
        assert fini.wait(10.0)
        resultats_file = sauvegarde.attendre_copies()
    finally:
        sauvegarde.definir_notificateur_copie(None)

    assert resultats
    assert resultats_file and resultats_file[0]["ok"] is False
    assert resultats[0]["ok"] is False
    assert "n'existe pas" in str(resultats[0]["message"])
    assert not source.exists()


def test_copie_externe_garde_huit_copies(tmp_path: Path) -> None:
    depot = tmp_path / sauvegarde.SOUS_DOSSIER_COPIE
    depot.mkdir()
    for jour in range(1, 10):
        dossier = depot / f"2026-01-{jour:02d}"
        dossier.mkdir()
        (dossier / "MANIFESTE.json").write_text("{}", encoding="utf-8")

    sauvegarde._nettoyer_copies_externes(depot)

    restantes = sorted(chemin.name for chemin in depot.iterdir())
    assert len(restantes) == 8
    assert "2026-01-01" not in restantes
    assert "2026-01-09" in restantes


def test_copie_externe_refuse_le_dossier_des_sauvegardes(tmp_path: Path) -> None:
    source = tmp_path / "sauvegardes"
    source.mkdir()
    with pytest.raises(ValueError, match="sauvegardes"):
        sauvegarde.verifier_destination_copie(source, racine=source)


def test_copie_externe_refuse_un_dossier_de_travail(tmp_path: Path) -> None:
    chemins = _chemins(tmp_path)
    chemins.entree.mkdir(parents=True, exist_ok=True)
    with pytest.raises(ValueError, match="travail"):
        sauvegarde.verifier_destination_copie(chemins.entree, chemins=chemins)


def test_sauvegarde_refus_et_absence_base(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", tmp_path / "config")
    monkeypatch.setattr(sauvegarde, "verifier_chemins_travail", lambda *_a, **_k: (_ for _ in ()).throw(ValueError("refus")))
    assert sauvegarde.creer(chemins, tmp_path / "sauvegardes") == (None, 0)
    assert "refusée" in sauvegarde.dernier_echec

    monkeypatch.setattr(sauvegarde, "verifier_chemins_travail", lambda *_a, **_k: None)
    chemins.base_db.unlink(missing_ok=True)
    assert sauvegarde.creer(chemins, tmp_path / "sauvegardes2") == (None, 0)
    assert "copie de la base" in sauvegarde.dernier_echec


def test_sauvegarde_nettoyage_et_si_besoin(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", tmp_path / "config")
    BaseFactures(chemins.base_db)
    racine = tmp_path / "sauvegardes"
    racine.mkdir()
    for index in range(10):
        jour = date.today() - timedelta(days=index + 1)
        (racine / jour.isoformat()).mkdir()
        (racine / jour.isoformat() / "vieux.txt").write_text("x", encoding="utf-8")
    sauvegarde._nettoyer_anciennes(racine)
    assert len(list(racine.iterdir())) == sauvegarde.A_GARDER

    recent = date.today().isoformat()
    (racine / recent).mkdir()
    (racine / recent / "x.txt").write_text("x", encoding="utf-8")
    assert sauvegarde.si_besoin(chemins, racine) is None
    assert sauvegarde.derniere(racine)[0] == date.today()


def test_manifeste_et_copie_sqlite_en_erreur(tmp_path: Path) -> None:
    dossier = tmp_path / "sauvegarde"
    dossier.mkdir()
    assert sauvegarde.verifier_manifeste(dossier)[0] is False
    (dossier / "MANIFESTE.json").write_text("{invalide", encoding="utf-8")
    assert sauvegarde.verifier_manifeste(dossier)[0] is False
    (dossier / "MANIFESTE.json").write_text(json.dumps({"fichiers": []}), encoding="utf-8")
    assert sauvegarde.verifier_manifeste(dossier)[0] is False

    fichier = dossier / "x.txt"
    fichier.write_text("abc", encoding="utf-8")
    sauvegarde.ecrire_manifeste(dossier)
    valide, _ = sauvegarde.verifier_manifeste(dossier)
    assert valide is True
    fichier.write_text("change", encoding="utf-8")
    assert sauvegarde.verifier_manifeste(dossier)[0] is False

    assert sauvegarde.copier_base_sqlite(tmp_path / "absent.db", dossier / "copie.db") is False
    invalide = tmp_path / "invalide.db"
    invalide.write_text("pas sqlite", encoding="utf-8")
    assert sauvegarde._integrite_sqlite(invalide) is False
    assert sauvegarde.copier_base_sqlite(invalide, dossier / "copie2.db") is False


def test_sauvegarde_branches_erreur(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", tmp_path / "config")
    base = BaseFactures(chemins.base_db)
    _inserer(base, _facture())
    monkeypatch.setattr(sauvegarde, "_fichiers_attendus", lambda _chemins: 99)
    assert sauvegarde.creer(chemins, tmp_path / "sauvegardes") == (None, 0)
    assert "incomplète" in sauvegarde.dernier_echec

    monkeypatch.setattr(sauvegarde, "_fichiers_attendus", lambda _chemins: 2)
    monkeypatch.setattr(sauvegarde, "verifier_manifeste", lambda _dossier: (False, "bad"))
    assert sauvegarde.creer(chemins, tmp_path / "sauvegardes2") == (None, 0)
    assert "vérification" in sauvegarde.dernier_echec

    monkeypatch.setattr(sauvegarde, "verifier_manifeste", lambda _dossier: (True, ""))
    monkeypatch.setattr(
        sauvegarde,
        "ecrire_manifeste",
        lambda _dossier, **_kwargs: (_ for _ in ()).throw(OSError("manifeste")),
    )
    assert sauvegarde.creer(chemins, tmp_path / "sauvegardes3") == (None, 0)


def test_sauvegarde_sans_dossier_et_etat_vide(tmp_path: Path) -> None:
    assert sauvegarde._sauvegardes(tmp_path / "absent") == []
    assert sauvegarde.derniere(tmp_path / "absent") == (None, 0)
    etat = sauvegarde.etat(tmp_path / "absent")
    assert etat["sauvegarde_fichiers"] == 0
    assert "Aucune sauvegarde" in str(etat["sauvegarde_texte"])
    assert sauvegarde._dossier_du_jour(tmp_path / "pas-une-date") is None


# ---------------------------------------------------------------------------
# Corrections
# ---------------------------------------------------------------------------


def test_lecture_montants_dates_et_nouveaux_montants() -> None:
    assert corrections.lire_montant("1 234,56 €") == 1234.56
    assert corrections.lire_montant("0") is None
    assert corrections.lire_montant("") is None
    assert corrections.lire_date("05/11/2026") == "2026-11-05"
    assert corrections.lire_date("2026-11-05") == "2026-11-05"
    assert corrections.lire_date("2026-13-01") is None
    assert corrections._texte_propre("  A   B  ") == "A B"

    base = BaseFactures.__new__(BaseFactures)
    facture = _facture()
    # FactureEnBase suffit pour le calcul : on utilise un objet compatible.
    from src.database import FactureEnBase

    en_base = FactureEnBase(
        id=1,
        fournisseur=facture.fournisseur_brut,
        fournisseur_normalise="ACME",
        numero_facture=facture.numero_facture,
        date_facture=facture.date_facture,
        type="FACTURE",
        montant_ht=facture.montant_ht,
        montant_tva_total=facture.montant_tva_total,
        montant_ttc=facture.montant_ttc,
        ventilation=[{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}],
        source="test",
        fichier_archive="",
    )
    ht, tva, ventilation = corrections._nouveaux_montants(en_base, 240.0)
    assert ht == 200.0 and tva == 40.0
    assert ventilation[0]["base_ht"] == 200.0

    sans_ventilation = FactureEnBase(
        **{**en_base.__dict__, "ventilation": [], "montant_ht": 100.0, "montant_tva_total": 20.0}
    )
    ht, tva, _ = corrections._nouveaux_montants(sans_ventilation, 120.0)
    assert ht == 100.0 and tva == 20.0
    assert corrections._nouveaux_montants(
        FactureEnBase(
            **{
                **en_base.__dict__,
                "montant_ht": 0.0,
                "montant_ttc": 0.0,
                "ventilation": [],
            }
        ),
        100.0,
    )[0] == 100.0
    assert base is not None


def _base_avec_ventilation(ventilation: list[dict[str, float]]) -> FactureEnBase:
    ht = round(sum(ligne["base_ht"] for ligne in ventilation), 2)
    tva_total = round(sum(ligne["montant_tva"] for ligne in ventilation), 2)
    return FactureEnBase(
        id=1,
        fournisseur="ACME SARL",
        fournisseur_normalise="ACME_SARL",
        numero_facture="F-1",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=ht,
        montant_tva_total=tva_total,
        montant_ttc=round(ht + tva_total, 2),
        ventilation=ventilation,
        source="test",
        fichier_archive="",
    )


@pytest.mark.parametrize(
    ("ventilation", "total"),
    [
        ([{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}], 100.05),
        (
            [
                {"taux": 20.0, "base_ht": 250.0, "montant_tva": 50.0},
                {"taux": 10.0, "base_ht": 250.0, "montant_tva": 25.0},
            ],
            2496.91,
        ),
        (
            [
                {"taux": 20.0, "base_ht": 250.0, "montant_tva": 50.0},
                {"taux": 10.0, "base_ht": 250.0, "montant_tva": 25.0},
            ],
            500.01,
        ),
        (
            [
                {"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0},
                {"taux": 5.5, "base_ht": 50.0, "montant_tva": 2.75},
                {"taux": 2.1, "base_ht": 20.0, "montant_tva": 0.42},
            ],
            1234.56,
        ),
        ([{"taux": 0.0, "base_ht": 100.0, "montant_tva": 0.0}], 123.45),
    ],
)
def test_nouveaux_montants_toujours_acceptes_par_le_controle_tva(
    ventilation: list[dict[str, float]], total: float
) -> None:
    facture = _base_avec_ventilation(ventilation)
    ht, tva_total, lignes = corrections._nouveaux_montants(facture, total)
    assert tva.anomalies_facture(ht, tva_total, total, lignes) == []
    assert [ligne["taux"] for ligne in lignes] == [
        ligne["taux"] for ligne in ventilation
    ]


def test_lire_taux_tva() -> None:
    assert corrections.lire_taux_tva("20") == 20.0
    assert corrections.lire_taux_tva("20 %") == 20.0
    assert corrections.lire_taux_tva("5,5") == 5.5
    assert corrections.lire_taux_tva("5.5 %") == 5.5
    assert corrections.lire_taux_tva("2,1") == 2.1
    assert corrections.lire_taux_tva("10") == 10.0
    assert corrections.lire_taux_tva("") is None
    assert corrections.lire_taux_tva("8,5") is None
    assert corrections.lire_taux_tva("0") is None
    assert corrections.lire_taux_tva("inconnu") is None


def test_nouveaux_montants_refuse_un_taux_sans_compte() -> None:
    facture = _base_avec_ventilation(
        [{"taux": 8.5, "base_ht": 100.0, "montant_tva": 8.5}]
    )
    with pytest.raises(ValueError, match="compte comptable"):
        corrections._nouveaux_montants(facture, 120.0)


def test_nouveaux_montants_avec_taux_impose() -> None:
    facture = _base_avec_ventilation(
        [{"taux": 8.5, "base_ht": 100.0, "montant_tva": 8.5}]
    )
    ht, tva_total, lignes = corrections._nouveaux_montants(facture, 108.5, 20.0)
    assert [ligne["taux"] for ligne in lignes] == [20.0]
    assert round(ht + tva_total, 2) == 108.5
    assert tva.anomalies_facture(ht, tva_total, 108.5, lignes) == []

    with pytest.raises(ValueError, match="compte comptable"):
        corrections._nouveaux_montants(facture, 108.5, 8.5)


def test_nouveaux_montants_privilegie_une_somme_exacte() -> None:
    facture = _base_avec_ventilation(
        [
            {"taux": 20.0, "base_ht": 250.0, "montant_tva": 50.0},
            {"taux": 10.0, "base_ht": 250.0, "montant_tva": 25.0},
        ]
    )
    ht, tva_total, lignes = corrections._nouveaux_montants(facture, 2496.91)
    assert round(ht + tva_total, 2) == 2496.91
    assert tva.anomalies_facture(ht, tva_total, 2496.91, lignes) == []


def _facture_en_base(tmp_path: Path) -> tuple[Chemins, BaseFactures, int]:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    identifiant = _inserer(base, _facture())
    return chemins, base, identifiant


def test_modifier_et_annuler(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    chemins, base, identifiant = _facture_en_base(tmp_path)
    monkeypatch.setattr(corrections, "rafraichir_exports", lambda *_a, **_k: [])
    ok, message = corrections.modifier(
        chemins, identifiant, "Nouveau Fournisseur", "N-2", "01/02/2026", "240,00"
    )
    assert ok is True
    assert "corrigée" in message
    assert base.obtenir(identifiant).montant_ttc == 240.0

    assert corrections.modifier(chemins, 999, "A", "B", "01/01/2026", "10") [0] is False
    assert corrections.modifier(chemins, identifiant, "", "B", "01/01/2026", "10")[0] is False
    assert corrections.modifier(chemins, identifiant, "A", "", "01/01/2026", "10")[0] is False
    assert corrections.modifier(chemins, identifiant, "A", "B", "mauvaise", "10")[0] is False
    assert corrections.modifier(chemins, identifiant, "A", "B", "01/01/2026", "0")[0] is False

    autre = _inserer(base, _facture(numero="N-3"))
    assert corrections.modifier(chemins, autre, "Nouveau Fournisseur", "N-2", "01/02/2026", "10")[0] is False

    ok_annulation, message_annulation = corrections.annuler(chemins, identifiant)
    assert ok_annulation is True
    assert "retirée" in message_annulation
    assert base.obtenir(identifiant) is None
    assert corrections.annuler(chemins, 999)[0] is False


def test_modifier_refuse_un_montant_incompatible_sans_toucher_la_base(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    facture = FactureExtraite(
        type_document="facture",
        fournisseur_brut="ACME SARL",
        numero_facture="F-85",
        date_facture="2026-01-15",
        montant_ht=100.0,
        ventilation_tva=[LigneTVA(taux=8.5, base_ht=100.0, montant_tva=8.5)],
        montant_tva_total=8.5,
        montant_ttc=108.5,
        est_un_avoir=False,
    )
    identifiant = _inserer(base, facture)

    def ne_doit_pas_rafraichir(*_args: object, **_kwargs: object) -> list[str]:
        raise AssertionError("export lance malgre le refus")

    monkeypatch.setattr(corrections, "rafraichir_exports", ne_doit_pas_rafraichir)
    ok, message = corrections.modifier(
        chemins, identifiant, "ACME SARL", "F-85", "2026-01-15", "120,00"
    )

    assert ok is False
    assert "pas été enregistrée" in message
    assert "compte comptable" in message
    inchangee = base.obtenir(identifiant)
    assert inchangee is not None
    assert (
        inchangee.montant_ht,
        inchangee.montant_tva_total,
        inchangee.montant_ttc,
    ) == (100.0, 8.5, 108.5)
    assert inchangee.ventilation == [
        {"taux": 8.5, "base_ht": 100.0, "montant_tva": 8.5}
    ]


def _inserer_avec_pdf(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> int:
    pdf = chemins.archives / "ACME" / "facture.pdf"
    pdf.parent.mkdir(parents=True, exist_ok=True)
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    with pdf.open("wb") as flux:
        redacteur.write(flux)
    identifiant = base.enregistrer(
        facture,
        hashlib.sha256(pdf.read_bytes()).hexdigest(),
        "test",
        "facture.pdf",
    )
    base.definir_archive(identifiant, str(pdf))
    return identifiant


def test_correction_facture_ne_bloque_pas_l_export_comptable(
    tmp_path: Path,
) -> None:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    facture = FactureExtraite(
        type_document="facture",
        fournisseur_brut="ACME SARL",
        numero_facture="F-575",
        date_facture="2026-01-15",
        montant_ht=500.0,
        ventilation_tva=[
            LigneTVA(taux=20.0, base_ht=250.0, montant_tva=50.0),
            LigneTVA(taux=10.0, base_ht=250.0, montant_tva=25.0),
        ],
        montant_tva_total=75.0,
        montant_ttc=575.0,
        est_un_avoir=False,
    )
    identifiant = _inserer_avec_pdf(chemins, base, facture)

    ok, message = corrections.modifier(
        chemins, identifiant, "ACME SARL", "F-575", "2026-01-15", "2496,91"
    )

    assert ok is True, message
    assert "Points à vérifier" not in message
    corrigee = base.obtenir(identifiant)
    assert corrigee is not None
    assert corrigee.montant_ttc == 2496.91
    assert round(corrigee.montant_ht + corrigee.montant_tva_total, 2) == 2496.91
    assert (
        tva.anomalies_facture(
            corrigee.montant_ht,
            corrigee.montant_tva_total,
            corrigee.montant_ttc,
            corrigee.ventilation,
        )
        == []
    )
    assert export_comptable.preparer(base, chemins)["ok"] is True


def test_correction_repare_une_facture_deja_bloquee(tmp_path: Path) -> None:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    facture = FactureExtraite(
        type_document="facture",
        fournisseur_brut="ACME SARL",
        numero_facture="F-575",
        date_facture="2026-01-15",
        montant_ht=2171.22,
        ventilation_tva=[
            LigneTVA(taux=20.0, base_ht=1085.61, montant_tva=217.12),
            LigneTVA(taux=10.0, base_ht=1085.61, montant_tva=108.57),
        ],
        montant_tva_total=325.69,
        montant_ttc=2496.91,
        est_un_avoir=False,
    )
    identifiant = _inserer_avec_pdf(chemins, base, facture)

    ok, message = corrections.modifier(
        chemins, identifiant, "ACME SARL", "F-575", "2026-01-16", "2496,91"
    )

    assert ok is True, message
    assert "Points à vérifier" not in message
    corrigee = base.obtenir(identifiant)
    assert corrigee is not None
    assert corrigee.date_facture == "2026-01-16"
    assert (
        tva.anomalies_facture(
            corrigee.montant_ht,
            corrigee.montant_tva_total,
            corrigee.montant_ttc,
            corrigee.ventilation,
        )
        == []
    )
    assert export_comptable.preparer(base, chemins)["ok"] is True


@pytest.mark.parametrize(
    ("taux", "attendu"),
    [("20", 20.0), ("10", 10.0), ("5,5", 5.5), ("2,1", 2.1)],
)
def test_modifier_corrige_un_taux_sans_compte(
    tmp_path: Path, taux: str, attendu: float
) -> None:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    facture = FactureExtraite(
        type_document="facture",
        fournisseur_brut="ACME SARL",
        numero_facture="F-85",
        date_facture="2026-01-15",
        montant_ht=100.0,
        ventilation_tva=[LigneTVA(taux=8.5, base_ht=100.0, montant_tva=8.5)],
        montant_tva_total=8.5,
        montant_ttc=108.5,
        est_un_avoir=False,
    )
    identifiant = _inserer_avec_pdf(chemins, base, facture)

    ok, message = corrections.modifier(
        chemins,
        identifiant,
        "ACME SARL",
        "F-85",
        "2026-01-15",
        "108,50",
        "FACTURE",
        taux,
    )

    assert ok is True, message
    assert "taux de TVA" in message
    corrigee = base.obtenir(identifiant)
    assert corrigee is not None
    assert base.compter() == 1
    assert corrigee.montant_ttc == 108.5
    assert [ligne["taux"] for ligne in corrigee.ventilation] == [attendu]
    assert (
        tva.anomalies_facture(
            corrigee.montant_ht,
            corrigee.montant_tva_total,
            corrigee.montant_ttc,
            corrigee.ventilation,
        )
        == []
    )
    assert export_comptable.preparer(base, chemins)["ok"] is True


def test_modifier_corrige_seulement_les_lignes_sans_compte(tmp_path: Path) -> None:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    facture = FactureExtraite(
        type_document="facture",
        fournisseur_brut="ACME SARL",
        numero_facture="F-MIXTE",
        date_facture="2026-01-15",
        montant_ht=200.0,
        ventilation_tva=[
            LigneTVA(taux=20.0, base_ht=100.0, montant_tva=20.0),
            LigneTVA(taux=8.5, base_ht=100.0, montant_tva=8.5),
        ],
        montant_tva_total=28.5,
        montant_ttc=228.5,
        est_un_avoir=False,
    )
    identifiant = _inserer_avec_pdf(chemins, base, facture)
    assert export_comptable.preparer(base, chemins)["ok"] is False

    ok, message = corrections.modifier(
        chemins,
        identifiant,
        "ACME SARL",
        "F-MIXTE",
        "2026-01-15",
        "228,50",
        "FACTURE",
        "20",
    )

    assert ok is True, message
    corrigee = base.obtenir(identifiant)
    assert corrigee is not None
    assert corrigee.montant_ttc == 228.5
    assert corrigee.ventilation == [
        {"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0},
        {"taux": 20.0, "base_ht": 90.42, "montant_tva": 18.08},
    ]
    assert (
        tva.anomalies_facture(
            corrigee.montant_ht,
            corrigee.montant_tva_total,
            corrigee.montant_ttc,
            corrigee.ventilation,
        )
        == []
    )
    assert export_comptable.preparer(base, chemins)["ok"] is True


def test_modifier_corrige_deux_lignes_sans_compte_sans_changer_le_ttc(
    tmp_path: Path,
) -> None:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    facture = FactureExtraite(
        type_document="facture",
        fournisseur_brut="ACME SARL",
        numero_facture="F-DOUBLE",
        date_facture="2026-01-15",
        montant_ht=100.0,
        ventilation_tva=[
            LigneTVA(taux=8.5, base_ht=60.0, montant_tva=5.1),
            LigneTVA(taux=8.5, base_ht=40.0, montant_tva=3.4),
        ],
        montant_tva_total=8.5,
        montant_ttc=108.5,
        est_un_avoir=False,
    )
    identifiant = _inserer_avec_pdf(chemins, base, facture)
    assert export_comptable.preparer(base, chemins)["ok"] is False

    ok, message = corrections.modifier(
        chemins,
        identifiant,
        "ACME SARL",
        "F-DOUBLE",
        "2026-01-15",
        "108,50",
        "FACTURE",
        "20",
    )

    assert ok is True, message
    corrigee = base.obtenir(identifiant)
    assert corrigee is not None
    assert corrigee.montant_ttc == 108.5
    assert corrigee.ventilation == [
        {"taux": 20.0, "base_ht": 54.25, "montant_tva": 10.85},
        {"taux": 20.0, "base_ht": 36.17, "montant_tva": 7.23},
    ]
    assert (
        tva.anomalies_facture(
            corrigee.montant_ht,
            corrigee.montant_tva_total,
            corrigee.montant_ttc,
            corrigee.ventilation,
        )
        == []
    )
    assert export_comptable.preparer(base, chemins)["ok"] is True


def test_modifier_corrige_un_taux_sans_compte_arrondi_a_zero(tmp_path: Path) -> None:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    facture = FactureExtraite(
        type_document="facture",
        fournisseur_brut="ACME SARL",
        numero_facture="F-PETIT",
        date_facture="2026-01-15",
        montant_ht=100.05,
        ventilation_tva=[
            LigneTVA(taux=8.5, base_ht=0.05, montant_tva=0.0),
            LigneTVA(taux=8.5, base_ht=100.0, montant_tva=8.5),
        ],
        montant_tva_total=8.5,
        montant_ttc=108.55,
        est_un_avoir=False,
    )
    identifiant = _inserer_avec_pdf(chemins, base, facture)

    ok, message = corrections.modifier(
        chemins,
        identifiant,
        "ACME SARL",
        "F-PETIT",
        "2026-01-15",
        "108,55",
        "FACTURE",
        "20",
    )

    assert ok is True, message
    corrigee = base.obtenir(identifiant)
    assert corrigee is not None
    assert corrigee.montant_ttc == 108.55
    assert [ligne["taux"] for ligne in corrigee.ventilation] == [20.0, 20.0]
    assert (
        tva.anomalies_facture(
            corrigee.montant_ht,
            corrigee.montant_tva_total,
            corrigee.montant_ttc,
            corrigee.ventilation,
        )
        == []
    )
    assert export_comptable.preparer(base, chemins)["ok"] is True


def test_modifier_garde_une_ligne_exoneree_en_corrigeant_le_taux(
    tmp_path: Path,
) -> None:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    facture = FactureExtraite(
        type_document="facture",
        fournisseur_brut="ACME SARL",
        numero_facture="F-EXO",
        date_facture="2026-01-15",
        montant_ht=200.0,
        ventilation_tva=[
            LigneTVA(taux=0.0, base_ht=100.0, montant_tva=0.0),
            LigneTVA(taux=8.5, base_ht=100.0, montant_tva=8.5),
        ],
        montant_tva_total=8.5,
        montant_ttc=208.5,
        est_un_avoir=False,
    )
    identifiant = _inserer_avec_pdf(chemins, base, facture)

    ok, message = corrections.modifier(
        chemins,
        identifiant,
        "ACME SARL",
        "F-EXO",
        "2026-01-15",
        "208,50",
        "FACTURE",
        "20",
    )

    assert ok is True, message
    corrigee = base.obtenir(identifiant)
    assert corrigee is not None
    assert corrigee.ventilation == [
        {"taux": 0.0, "base_ht": 100.0, "montant_tva": 0.0},
        {"taux": 20.0, "base_ht": 90.42, "montant_tva": 18.08},
    ]
    assert export_comptable.preparer(base, chemins)["ok"] is True


def test_modifier_refuse_un_taux_choisi_sans_compte(tmp_path: Path) -> None:
    chemins, base, identifiant = _facture_en_base(tmp_path)
    avant = base.obtenir(identifiant)

    ok, message = corrections.modifier(
        chemins,
        identifiant,
        "ACME SARL",
        "F-1",
        "2026-01-15",
        "120,00",
        "FACTURE",
        "8,5",
    )

    assert ok is False
    assert "compte comptable" in message
    assert base.obtenir(identifiant) == avant


def test_modifier_refuse_un_taux_si_aucune_ligne_a_corriger(tmp_path: Path) -> None:
    chemins, base, identifiant = _facture_en_base(tmp_path)
    avant = base.obtenir(identifiant)

    ok, message = corrections.modifier(
        chemins,
        identifiant,
        "ACME SARL",
        "F-1",
        "2026-01-15",
        "120,00",
        "FACTURE",
        "10",
    )

    assert ok is False
    assert "pas de taux" in message
    assert base.obtenir(identifiant) == avant


def test_modifier_ne_confond_pas_deux_entites_juridiques(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins, base, _ = _facture_en_base(tmp_path)
    sas = _inserer(base, _facture(fournisseur="ACME SAS", numero="F-2"))
    monkeypatch.setattr(corrections, "rafraichir_exports", lambda *_a, **_k: [])

    ok, message = corrections.modifier(
        chemins, sas, "ACME SAS", "F-1", "01/02/2026", "120"
    )

    assert ok is True, message
    assert base.compter() == 2
    assert base.facture_par_entite("ACME SAS", "F-1") is not None
    assert base.facture_par_entite("ACME SARL", "F-1") is not None


def test_modifier_doublon_et_erreur_base(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins, base, identifiant = _facture_en_base(tmp_path)
    _inserer(base, _facture(numero="F-2"))
    monkeypatch.setattr(corrections, "rafraichir_exports", lambda *_a, **_k: [])
    ok, message = corrections.modifier(
        chemins, identifiant, "ACME SARL", "F-2", "01/02/2026", "120"
    )
    assert ok is False and "déjà" in message

    monkeypatch.setattr(
        BaseFactures,
        "mettre_a_jour",
        lambda *_a, **_k: (_ for _ in ()).throw(RuntimeError("base")),
    )
    ok, message = corrections.modifier(
        chemins, identifiant, "ACME SARL", "F-9", "01/02/2026", "120"
    )
    assert ok is False and "instant" in message


def test_deplacer_archive_et_annulation_pdf(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins, base, identifiant = _facture_en_base(tmp_path)
    facture = base.obtenir(identifiant)
    assert corrections._deplacer_archive(chemins, base, facture, "ACME", "2026-01-15", "F-1") == ("", [])
    source = chemins.archives / "ACME" / "ancien.pdf"
    source.parent.mkdir(parents=True)
    source.write_bytes(b"%PDF")
    base.definir_archive(identifiant, str(source))
    facture = base.obtenir(identifiant)
    nouveau, alertes = corrections._deplacer_archive(
        chemins, base, facture, "ACME", "2026-01-16", "F-2"
    )
    assert not alertes
    assert nouveau.endswith("2026-01-16_ACME_F-2.pdf")
    assert not source.exists()

    source2 = chemins.archives / "ACME" / "absent.pdf"
    base.definir_archive(identifiant, str(source2))
    _, alertes = corrections._deplacer_archive(chemins, base, base.obtenir(identifiant), "ACME", "2026-01-16", "F-3")
    assert alertes

    monkeypatch.setattr(corrections.shutil, "move", lambda *_a, **_k: (_ for _ in ()).throw(OSError("move")))
    _, alertes = corrections._deplacer_archive(chemins, base, facture, "ACME", "2026-01-17", "F-4")
    assert alertes


def test_annuler_pdf_absent_et_rafraichir(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    chemins, base, identifiant = _facture_en_base(tmp_path)
    assert corrections._ranger_pdf_annule(chemins, base.obtenir(identifiant))[3] is True
    monkeypatch.setattr(corrections, "rafraichir_exports", lambda *_a, **_k: ["alerte"])
    ok, message = corrections.annuler(chemins, identifiant)
    assert ok is True and "alerte" in message

    base2 = BaseFactures(chemins.base_db)
    _inserer(base2, _facture(numero="F-10"))
    facture = base2.toutes_les_factures()[-1]
    pdf = chemins.archives / "ACME" / "f.pdf"
    pdf.parent.mkdir(parents=True, exist_ok=True)
    pdf.write_bytes(b"pdf")
    base2.definir_archive(facture.id, str(pdf))
    message, _, _, ok = corrections._ranger_pdf_annule(chemins, base2.obtenir(facture.id))
    assert ok is True and "déplacé" in message
    assert not pdf.exists()

    copie = chemins.comptable / "factures" / "ACME"
    copie.mkdir(parents=True)
    (copie / "f.pdf").write_bytes(b"pdf")
    corrections._retirer_copie_comptable(chemins, base2.obtenir(facture.id))
    assert not (copie / "f.pdf").exists()


def test_rafraichir_exports_en_erreur(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    monkeypatch.setattr(corrections.excel_manager, "synchroniser", lambda *_a, **_k: (_ for _ in ()).throw(OSError("excel")))
    monkeypatch.setattr(corrections.export_comptable, "preparer", lambda *_a, **_k: (_ for _ in ()).throw(OSError("comptable")))
    alertes = corrections.rafraichir_exports(base, chemins)
    assert len(alertes) == 2


# ---------------------------------------------------------------------------
# Relances
# ---------------------------------------------------------------------------


def test_relances_ecarter_et_analyser(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    fichier = tmp_path / "relances.json"
    monkeypatch.setattr(relances, "FICHIER_ECARTES", fichier)
    monkeypatch.setattr(relances, "CONFIG_DIR", tmp_path / "config")
    relances.reinitialiser()
    assert relances._lire_ecartes() == {}
    fichier.write_text("{invalide", encoding="utf-8")
    assert relances._lire_ecartes() == {}
    fichier.write_text(json.dumps(["pas", "dict"]), encoding="utf-8")
    assert relances._lire_ecartes() == {}
    relances.ecarter("ACME", "2026-01-01")
    assert relances._lire_ecartes()["ACME"] == "2026-01-01"
    relances.ecarter("", "")
    relances.reinitialiser()
    assert not fichier.exists()

    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    debut = date(2026, 1, 1)
    for index in range(6):
        jour = debut + timedelta(days=30 * index)
        _inserer(base, _facture(numero=f"F-{index}", jour=jour.isoformat()))
    resultat = relances.analyser(chemins, aujourd_hui=date(2026, 12, 14))
    assert resultat["total"] == 1
    assert resultat["fournisseurs"][0]["fournisseur"] == "ACME"
    assert resultat["fournisseurs"][0]["retard_jours"] > 0

    relances.ecarter("ACME", resultat["fournisseurs"][0]["derniere"])
    assert relances.analyser(chemins, aujourd_hui=date(2026, 12, 14))["total"] == 0


def test_relances_irregulieres_et_erreurs(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    chemins = _chemins(tmp_path)
    assert relances.analyser(chemins, aujourd_hui=date(2026, 1, 1))["total"] == 0
    base = BaseFactures(chemins.base_db)
    dates = ["2026-01-01", "2026-01-06", "2026-01-16", "2026-02-05", "2026-03-17", "2026-06-05"]
    for index, jour in enumerate(dates):
        _inserer(base, _facture(numero=f"F-{index}", jour=jour))
    assert relances.analyser(chemins, aujourd_hui=date(2026, 12, 14))["total"] == 0

    assert relances._dates_factures([]) == []
    assert relances._mediane([10, 20, 30]) == 20.0
    assert relances._lire_ecartes() == {}


# ---------------------------------------------------------------------------
# Doublons
# ---------------------------------------------------------------------------


def test_doublons_numeros_et_analyse(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    assert doublons._numero_reduit("F-52 30") == "f5230"
    assert doublons._numeros_proches("F5230369115", "F5230369115002")
    assert not doublons._numeros_proches("F123", "F123456")
    assert not doublons._numeros_proches("", "F123456")
    assert doublons._jours("2026-01-01") == date(2026, 1, 1)
    assert doublons._jours("invalide") is None

    fichier = tmp_path / "doublons.json"
    monkeypatch.setattr(doublons, "FICHIER_ECARTES", fichier)
    monkeypatch.setattr(doublons, "CONFIG_DIR", tmp_path / "config")
    doublons.reinitialiser()
    assert doublons._lire_ecartes() == set()
    fichier.write_text("{invalide", encoding="utf-8")
    assert doublons._lire_ecartes() == set()
    fichier.write_text(json.dumps(["x"]), encoding="utf-8")
    assert doublons._lire_ecartes() == {"x"}

    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    _inserer(base, _facture(numero="F5230369115", jour="2026-01-01", montant_ttc=120))
    _inserer(base, _facture(numero="F5230369115002", jour="2026-01-03", montant_ttc=120))
    resultat = doublons.analyser(chemins)
    assert resultat["total"] >= 1
    paire = resultat["paires"][0]
    assert paire["motif"] == "numero_proche"

    doublons.ecarter(paire["cle"])
    assert doublons.analyser(chemins)["total"] == 0
    doublons.ecarter("")
    doublons.reinitialiser()
    assert not fichier.exists()


def test_doublons_meme_montant_et_erreurs(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    _inserer(base, _facture(numero="A-111", jour="2026-01-01", montant_ttc=120))
    _inserer(base, _facture(numero="B-222", jour="2026-01-05", montant_ttc=120))
    resultat = doublons.analyser(chemins)
    assert resultat["total"] == 1
    assert resultat["paires"][0]["motif"] == "meme_montant"
    assert doublons._resume(base.toutes_les_factures()[0])["montant"] == 120.0
    assert doublons._cle_paire(base.toutes_les_factures()[0], base.toutes_les_factures()[1]) in (
        "1|2",
        "2|1",
    )
    assert doublons.analyser(chemins)["total"] == 1


# ---------------------------------------------------------------------------
# Copies Numbers
# ---------------------------------------------------------------------------


def test_corrections_branches_complementaires(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from src.database import FactureEnBase

    assert corrections.lire_montant("10000001") is None
    assert corrections.lire_date("01/01/2099") is None
    en_base = FactureEnBase(
        id=1,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-1",
        date_facture="2026-01-01",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=15.0,
        montant_ttc=115.0,
        ventilation=[
            {"taux": 20.0, "base_ht": 50.0, "montant_tva": 10.0},
            {"taux": 10.0, "base_ht": 50.0, "montant_tva": 5.0},
        ],
        source="test",
        fichier_archive="",
    )
    ht, tva_totale, lignes = corrections._nouveaux_montants(en_base, 240.0)
    assert len(lignes) == 2
    assert abs(ht + tva_totale - 240.0) <= 0.02
    assert tva.anomalies_facture(ht, tva_totale, 240.0, lignes) == []

    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    monkeypatch.setattr(corrections.excel_manager, "synchroniser", lambda *_a, **_k: None)
    monkeypatch.setattr(
        corrections.export_comptable,
        "preparer",
        lambda *_a, **_k: {"avertissements": ["comptable"]},
    )
    assert corrections.rafraichir_exports(base, chemins) == ["comptable"]

    source = chemins.archives / "ACME" / "facture.pdf"
    source.parent.mkdir(parents=True)
    source.write_bytes(b"pdf")
    identifiant = _inserer(base, _facture())
    base.definir_archive(identifiant, str(source))
    monkeypatch.setattr(
        base,
        "definir_archive",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("sqlite")),
    )
    _, alertes = corrections._deplacer_archive(
        chemins, base, base.obtenir(identifiant), "ACME", "2026-01-16", "F-2"
    )
    assert alertes


def test_annuler_erreurs_base(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    chemins = _chemins(tmp_path)
    base = BaseFactures(chemins.base_db)
    identifiant = _inserer(base, _facture())
    monkeypatch.setattr(corrections, "rafraichir_exports", lambda *_a, **_k: [])
    monkeypatch.setattr(
        BaseFactures,
        "supprimer",
        lambda *_a, **_k: (_ for _ in ()).throw(RuntimeError("base")),
    )
    assert corrections.annuler(chemins, identifiant)[0] is False
    assert BaseFactures(chemins.base_db).obtenir(identifiant) is not None

    monkeypatch.setattr(BaseFactures, "supprimer", lambda *_a, **_k: False)
    assert corrections.annuler(chemins, identifiant)[0] is False


def test_sauvegarde_cible_existante_et_copier(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(sauvegarde, "CONFIG_DIR", tmp_path / "config")
    base = BaseFactures(chemins.base_db)
    _inserer(base, _facture())
    racine = tmp_path / "sauvegardes"
    cible = racine / date.today().isoformat()
    cible.mkdir(parents=True)
    (cible / "ancien.txt").write_text("ancien", encoding="utf-8")
    dossier, copies = sauvegarde.creer(chemins, racine)
    assert dossier == cible
    assert copies == 2
    assert not (cible / "ancien.txt").exists()

    assert sauvegarde._copier_arbre(tmp_path / "absent", tmp_path / "cible") == 0
    monkeypatch.setattr(
        sauvegarde.coffre,
        "chiffrer",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("copie")),
    )
    source = tmp_path / "source.txt"
    source.write_text("x", encoding="utf-8")
    assert sauvegarde._copier(source, tmp_path) is False


def test_sauvegarde_si_besoin_echec(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(sauvegarde, "creer", lambda *_a, **_k: (None, 0))
    assert sauvegarde.si_besoin(chemins, tmp_path / "sauvegardes") is None
    assert "automatique" in sauvegarde.dernier_echec


def test_relances_complementaires(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(relances, "FICHIER_ECARTES", tmp_path / "relances.json")
    monkeypatch.setattr(relances, "CONFIG_DIR", tmp_path / "config")
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(
        relances,
        "BaseFactures",
        lambda *_a, **_k: (_ for _ in ()).throw(RuntimeError("base")),
    )
    assert relances.analyser(chemins)["total"] == 0
    monkeypatch.setattr(relances, "BaseFactures", BaseFactures)
    assert relances._dates_factures([
        SimpleNamespace(type="FACTURE", date_facture="2026-01-01"),
        SimpleNamespace(type="AVOIR", date_facture="2026-01-02"),
        SimpleNamespace(type="FACTURE", date_facture="invalide"),
    ]) == [date(2026, 1, 1)]

    monkeypatch.setattr(relances, "CONFIG_DIR", tmp_path / "config-dir")
    monkeypatch.setattr(
        Path,
        "write_text",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("disque")),
    )
    relances.ecarter("ACME", "2026-01-01")


def test_doublons_complementaires(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(doublons, "FICHIER_ECARTES", tmp_path / "doublons.json")
    monkeypatch.setattr(doublons, "CONFIG_DIR", tmp_path / "config")
    chemins = _chemins(tmp_path)
    monkeypatch.setattr(
        doublons,
        "BaseFactures",
        lambda *_a, **_k: (_ for _ in ()).throw(RuntimeError("base")),
    )
    assert doublons.analyser(chemins)["total"] == 0
    monkeypatch.setattr(doublons, "BaseFactures", BaseFactures)
    assert doublons._jours(None) is None
    first = SimpleNamespace(id=2, numero_facture="X", date_facture="2026-01-01", montant_ttc=1)
    second = SimpleNamespace(id=1, numero_facture="Y", date_facture="2026-01-01", montant_ttc=1)
    assert doublons._cle_paire(first, second) == "1|2"
    doublons.ecarter("1|2")
    doublons.ecarter("1|2")
    assert doublons._lire_ecartes() == {"1|2"}


def test_copies_numbers_plateformes_et_erreurs(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    chemins.suivi_xlsx.write_text("x", encoding="utf-8")
    chemins.tva_xlsx.write_text("x", encoding="utf-8")
    monkeypatch.setattr(copies_numbers.sys, "platform", "linux")
    copies_numbers.exporter(chemins)

    monkeypatch.setattr(copies_numbers.sys, "platform", "darwin")
    monkeypatch.setattr(copies_numbers, "_numbers_ouvert", lambda: False)
    copies_numbers.exporter(chemins)
    assert not chemins.suivi_xlsx.with_suffix(".numbers").exists()


def test_copies_numbers_succes_et_echec(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    chemins.suivi_xlsx.write_text("x", encoding="utf-8")
    chemins.tva_xlsx.write_text("x", encoding="utf-8")
    monkeypatch.setattr(copies_numbers.sys, "platform", "darwin")
    monkeypatch.setattr(copies_numbers, "_numbers_ouvert", lambda: True)

    def run(cmd: list[str], **_kwargs: object) -> SimpleNamespace:
        if cmd[0] == "pgrep":
            return SimpleNamespace(returncode=0, stderr="")
        script = cmd[2]
        marqueur = 'POSIX file "'
        debut = script.rfind(marqueur)
        if debut < 0:
            return SimpleNamespace(returncode=1, stderr="erreur")
        fin = script.find('"', debut + len(marqueur))
        cible = Path(script[debut + len(marqueur) : fin])
        cible.write_text("numbers", encoding="utf-8")
        return SimpleNamespace(returncode=0, stderr="")

    monkeypatch.setattr(copies_numbers.subprocess, "run", run)
    copies_numbers.exporter(chemins)
    assert chemins.suivi_xlsx.with_suffix(".numbers").is_file()
    assert chemins.tva_xlsx.with_suffix(".numbers").is_file()


def test_copies_numbers_echec_et_exception(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    chemins = _chemins(tmp_path)
    chemins.suivi_xlsx.write_text("x", encoding="utf-8")
    monkeypatch.setattr(copies_numbers.sys, "platform", "darwin")
    monkeypatch.setattr(copies_numbers, "_numbers_ouvert", lambda: True)
    monkeypatch.setattr(
        copies_numbers.subprocess,
        "run",
        lambda *_a, **_k: SimpleNamespace(returncode=1, stderr="refus"),
    )
    copies_numbers.exporter(chemins)
    assert not chemins.suivi_xlsx.with_suffix(".numbers").exists()

    monkeypatch.setattr(
        copies_numbers.subprocess,
        "run",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("osascript")),
    )
    copies_numbers.exporter(chemins)
