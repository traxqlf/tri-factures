"""Tests isoles de la correction d'avoir, de la remise a zero et des rapports."""

from __future__ import annotations

import json
import sqlite3
from pathlib import Path

import pytest

from src import (
    chiffrement_sauvegarde,
    correction_avoir,
    migration,
    reinitialisation,
    sauvegarde,
)
from src.config import Chemins
from src.database import BaseFactures
from src.extractor import FactureExtraite


def _rendre_negatif(chemins: Chemins, identifiant: int) -> None:
    with sqlite3.connect(chemins.base_db) as connexion:
        connexion.execute(
            """
            UPDATE factures
               SET montant_ht = -100.0,
                   montant_tva_total = -20.0,
                   montant_ttc = -120.0,
                   ventilation_json = ?
             WHERE id = ?
            """,
            (json.dumps([{"taux": 20.0, "base_ht": -100.0, "montant_tva": -20.0}]), identifiant),
        )


def _sauvegarde_valide(chemins: Chemins, tmp_path: Path) -> Path:
    dossier, _copies = sauvegarde.creer(chemins, tmp_path / "sauvegardes")
    assert dossier is not None
    return dossier


def _modifier_base_sauvegardee(dossier: Path, requete: str, parametres: tuple[object, ...] = ()) -> None:
    """Dechiffre, modifie puis rechiffre la base d'une sauvegarde de test."""
    import tempfile

    with tempfile.TemporaryDirectory() as temporaire:
        copie = Path(temporaire) / "factures.db"
        chiffrement_sauvegarde.dechiffrer_vers(dossier / "factures.db.enc", copie)
        with sqlite3.connect(copie) as connexion:
            connexion.execute(requete, parametres)
        chiffrement_sauvegarde.chiffrer(copie, dossier / "factures.db.enc")


def _journal_prepare(chemins: Chemins, tmp_path: Path, identifiant: int) -> Path:
    """Fabrique un journal prepare representant une correction interrompue."""
    proposition = correction_avoir.proposer(chemins, identifiant)
    racine = correction_avoir._journal_root(chemins)
    racine.mkdir(parents=True, exist_ok=True)
    transaction = racine / "correction-test"
    transaction.mkdir()
    rapport = tmp_path / "RAPPORT_MIGRATION.txt"
    instantane = correction_avoir._InstantaneFichiers(
        [chemins.suivi_xlsx, chemins.tva_xlsx, chemins.comptable, rapport],
        racine=transaction,
    )
    donnees = {
        "version": correction_avoir.JOURNAL_VERSION,
        "etat": "preparee",
        "transaction": transaction.name,
        "base_db": str(Path(chemins.base_db).resolve()),
        "identifiant": identifiant,
        "ligne": correction_avoir._ligne_journal(
            correction_avoir._ligne(chemins, identifiant)
        ),
        "rapport": str(rapport.resolve()),
        "fichiers": instantane.entrees,
    }
    correction_avoir._ecrire_journal(transaction, donnees)
    with sqlite3.connect(chemins.base_db) as connexion:
        connexion.execute(
            "UPDATE factures SET montant_ht=100, montant_tva_total=20, montant_ttc=120, ventilation_json=? WHERE id=?",
            (json.dumps([{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}]), identifiant),
        )
    assert proposition.actuel_ht < 0
    return transaction


# ---------------------------------------------------------------------------
# correction_avoir : proposition et instantane
# ---------------------------------------------------------------------------


def test_proposer_avoir_negatif(chemins: Chemins, base: BaseFactures, avoir: FactureExtraite) -> None:
    identifiant = base.enregistrer(avoir, "a" * 64, "test", "avoir.pdf")
    _rendre_negatif(chemins, identifiant)
    proposition = correction_avoir.proposer(chemins, identifiant)
    assert proposition.identifiant == identifiant
    assert proposition.actuel_ht == -100.0
    assert proposition.propose_ht == 100.0
    assert proposition.propose_tva == 20.0
    assert proposition.deja_appliquee is False
    assert proposition.ventilation_proposee[0]["base_ht"] == 100.0
    assert "actuel HT -100.00" in proposition.resume()


def test_proposer_refuse_facture_et_ligne_absente(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> None:
    identifiant = base.enregistrer(facture, "b" * 64, "test", "facture.pdf")
    with pytest.raises(ValueError, match="pas un avoir"):
        correction_avoir.proposer(chemins, identifiant)
    with pytest.raises(ValueError, match="introuvable"):
        correction_avoir.proposer(chemins, 9999)


def test_proposer_avoir_deja_positif(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite
) -> None:
    identifiant = base.enregistrer(avoir, "c" * 64, "test", "avoir.pdf")
    proposition = correction_avoir.proposer(chemins, identifiant)
    assert proposition.deja_appliquee is True
    assert proposition.propose_ttc == 60.0


def test_instantane_fichiers_et_depuis_entrees(tmp_path: Path) -> None:
    fichier = tmp_path / "fichier.txt"
    fichier.write_text("avant", encoding="utf-8")
    dossier = tmp_path / "dossier"
    dossier.mkdir()
    (dossier / "dedans.txt").write_text("dedans", encoding="utf-8")
    absent = tmp_path / "absent.txt"

    instantane = correction_avoir._InstantaneFichiers(
        [fichier, dossier, absent, fichier], racine=tmp_path / "instantane"
    )
    assert len(instantane.entrees) == 3
    fichier.write_text("apres", encoding="utf-8")
    (dossier / "dedans.txt").write_text("modifie", encoding="utf-8")
    assert instantane.restaurer() == []
    assert fichier.read_text(encoding="utf-8") == "avant"
    assert (dossier / "dedans.txt").read_text(encoding="utf-8") == "dedans"

    copie = Path(instantane.entrees[0]["copie"])
    assert copie.is_file()
    reconstruit = correction_avoir._InstantaneFichiers.depuis_entrees(
        tmp_path / "instantane", instantane.entrees
    )
    assert reconstruit.restaurer() == []
    instantane.fermer()


def test_instantane_rejette_copie_hors_transaction(tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="hors de la transaction"):
        correction_avoir._InstantaneFichiers.depuis_entrees(
            tmp_path / "transaction",
            [
                {
                    "cible": str(tmp_path / "cible.txt"),
                    "present": True,
                    "copie": str(tmp_path / "ailleurs.txt"),
                }
            ],
        )


# ---------------------------------------------------------------------------
# correction_avoir : sauvegarde, application, reprise
# ---------------------------------------------------------------------------


def test_verifier_sauvegarde(chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path) -> None:
    identifiant = base.enregistrer(avoir, "d" * 64, "test", "avoir.pdf")
    _rendre_negatif(chemins, identifiant)
    dossier = _sauvegarde_valide(chemins, tmp_path)
    proposition = correction_avoir.proposer(chemins, identifiant)
    assert correction_avoir._verifier_sauvegarde(proposition, dossier) == dossier

    with pytest.raises(ValueError, match="invalide"):
        correction_avoir._verifier_sauvegarde(proposition, tmp_path / "inconnu")
    (dossier / "factures.db.enc").unlink()
    with pytest.raises(ValueError, match="factures.db"):
        correction_avoir._verifier_sauvegarde(proposition, dossier)


def test_appliquer_correction_complete(chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path) -> None:
    identifiant = base.enregistrer(avoir, "e" * 64, "test", "avoir.pdf")
    _rendre_negatif(chemins, identifiant)
    dossier = _sauvegarde_valide(chemins, tmp_path)
    destination = tmp_path / "RAPPORT_MIGRATION.txt"
    proposition = correction_avoir.appliquer(
        chemins,
        dossier,
        identifiant=identifiant,
        confirmation="je_confirme",
        destination_rapport=destination,
    )
    assert proposition.propose_ttc == 120.0
    assert base.obtenir(identifiant).montant_ttc == 120.0
    assert destination.is_file()
    assert "CORRECTION APPLIQUÉE" in destination.read_text(encoding="utf-8")
    assert correction_avoir.reprendre(chemins) == []


def test_appliquer_refus_et_rollback(chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    identifiant = base.enregistrer(avoir, "f" * 64, "test", "avoir.pdf")
    _rendre_negatif(chemins, identifiant)
    dossier = _sauvegarde_valide(chemins, tmp_path)
    with pytest.raises(ValueError, match="Confirmation"):
        correction_avoir.appliquer(chemins, dossier, identifiant=identifiant)

    monkeypatch.setattr(
        correction_avoir.excel_manager,
        "synchroniser",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("classeur ouvert")),
    )
    with pytest.raises(RuntimeError, match="restauré"):
        correction_avoir.appliquer(
            chemins,
            dossier,
            identifiant=identifiant,
            confirmation="JE_CONFIRME",
            destination_rapport=tmp_path / "RAPPORT_MIGRATION.txt",
        )
    assert base.obtenir(identifiant).montant_ttc == 120.0


def test_appliquer_avoir_deja_corrige(chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path) -> None:
    identifiant = base.enregistrer(avoir, "1" * 64, "test", "avoir.pdf")
    dossier = _sauvegarde_valide(chemins, tmp_path)
    with pytest.raises(ValueError, match="déjà"):
        correction_avoir.appliquer(
            chemins, dossier, identifiant=identifiant, confirmation="JE_CONFIRME"
        )


def test_reprendre_journal_prepare_et_termine(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path
) -> None:
    identifiant = base.enregistrer(avoir, "2" * 64, "test", "avoir.pdf")
    _rendre_negatif(chemins, identifiant)
    transaction = _journal_prepare(chemins, tmp_path, identifiant)
    resultats = correction_avoir.reprendre(chemins)
    assert any("restauree" in resultat for resultat in resultats)
    assert base.obtenir(identifiant).montant_ttc == 120.0
    assert not transaction.exists()

    racine = correction_avoir._journal_root(chemins)
    terminee = racine / "correction-terminee"
    terminee.mkdir()
    correction_avoir._ecrire_journal(
        terminee,
        {
            "version": correction_avoir.JOURNAL_VERSION,
            "etat": "terminee",
            "base_db": str(Path(chemins.base_db).resolve()),
        },
    )
    assert correction_avoir.reprendre(chemins)
    assert not terminee.exists()


def test_reprendre_sans_journal_et_journal_invalide(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path
) -> None:
    assert correction_avoir.reprendre(chemins) == []
    racine = correction_avoir._journal_root(chemins)
    racine.mkdir(parents=True, exist_ok=True)
    orpheline = racine / "sans-journal"
    orpheline.mkdir()
    correction_avoir.reprendre(chemins)
    assert not orpheline.exists()

    invalide = racine / "invalide"
    invalide.mkdir()
    (invalide / "journal.json").write_text("{pas du json", encoding="utf-8")
    with pytest.raises(correction_avoir.RecuperationImpossible):
        correction_avoir.reprendre(chemins)
    assert invalide.exists()


# ---------------------------------------------------------------------------
# migration
# ---------------------------------------------------------------------------


def test_migration_analyser_et_rapport(
    chemins: Chemins,
    base: BaseFactures,
    avoir: FactureExtraite,
    facture: FactureExtraite,
    tmp_path: Path,
) -> None:
    identifiant_avoir = base.enregistrer(avoir, "3" * 64, "test", "avoir.pdf")
    _rendre_negatif(chemins, identifiant_avoir)
    identifiant = base.enregistrer(facture, "4" * 64, "test", "facture.pdf")
    base.definir_archive(identifiant, "archives/ACME/facture.pdf")
    archive = chemins.archives / "ACME" / "facture.pdf"
    archive.parent.mkdir(parents=True, exist_ok=True)
    archive.write_bytes(b"%PDF")
    base.definir_archive(identifiant, str(archive))
    orphelin = chemins.comptable / "factures" / "2026-01" / "orphelin.pdf"
    orphelin.parent.mkdir(parents=True, exist_ok=True)
    orphelin.write_bytes(b"%PDF")

    analyse = migration.analyser(chemins)
    assert analyse["total"] == 2
    assert len(analyse["avoirs_negatifs"]) == 1
    assert analyse["archives_introuvables"] == []
    assert analyse["pdf_orphelins"] == ["factures/2026-01/orphelin.pdf"]
    texte = migration._texte(analyse, chemins)
    assert "RAPPORT DE MIGRATION" in texte
    assert "PROPOSITION DE CORRECTION" in texte
    assert migration._date_sauvegarde("2026-01-15") == "15/01/2026"
    assert migration._montant_francais(12.5) == "+12,50 €"

    destination = migration.ecrire(chemins, chemin=tmp_path / "RAPPORT_TEST_MIGRATION.txt")
    assert "RAPPORT DE MIGRATION" in destination.read_text(encoding="utf-8")


def test_migration_archives_absentes_et_texte(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> None:
    identifiant = base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    base.definir_archive(identifiant, "archives/absent.pdf")
    analyse = migration.analyser(chemins)
    assert analyse["chemins_relatifs"] == 1
    assert len(analyse["archives_introuvables"]) == 1
    texte = migration._texte(analyse, chemins)
    assert "Chemins de PDF introuvables" in texte
    assert migration._date_sauvegarde("pas-une-date")
    erreur = migration._texte(
        {"erreur": "base cassee", "total": 0}, chemins
    )
    assert "ERREUR" in erreur


def test_migration_orphelins_nombreux(
    chemins: Chemins, base: BaseFactures
) -> None:
    racine = chemins.comptable / "factures" / "2026-01"
    racine.mkdir(parents=True, exist_ok=True)
    for index in range(51):
        (racine / f"orphelin-{index}.pdf").write_bytes(b"%PDF")
    analyse = migration.analyser(chemins)
    assert len(analyse["pdf_orphelins"]) == 51
    assert "et 1 autre" in migration._texte(analyse, chemins)


def test_migration_base_illisible(chemins: Chemins) -> None:
    chemins.base_db.unlink(missing_ok=True)
    analyse = migration.analyser(chemins)
    assert analyse["total"] == 0
    assert "Base illisible" in analyse["erreur"]


def test_migration_rapport_correction_et_refus(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, facture: FactureExtraite
) -> None:
    identifiant = base.enregistrer(avoir, "5" * 64, "test", "avoir.pdf")
    identifiant_facture = base.enregistrer(facture, "b" * 64, "test", "facture.pdf")
    destination = chemins.base_db.parent.parent / "RAPPORT_MIGRATION.txt"
    cible = migration.ecrire_rapport_correction_avoir(
        chemins,
        "2026-01-15",
        identifiant=identifiant,
        avant=(-50.0, -10.0, -60.0),
        apres=(50.0, 10.0, 60.0),
        destination=destination,
    )
    assert "CORRECTION APPLIQUÉE" in cible.read_text(encoding="utf-8")
    with pytest.raises(ValueError, match="introuvable"):
        migration.ecrire_rapport_correction_avoir(
            chemins, "2026-01-15", identifiant=999, avant=(0, 0, 0), apres=(0, 0, 0)
        )
    with pytest.raises(ValueError, match="pas un avoir"):
        migration.ecrire_rapport_correction_avoir(
            chemins,
            "2026-01-15",
            identifiant=identifiant_facture,
            avant=(0, 0, 0),
            apres=(0, 0, 0),
        )


def test_migration_rapport_montants_et_avoir_restant(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite
) -> None:
    identifiant = base.enregistrer(avoir, "1" * 64, "test", "avoir.pdf")
    with pytest.raises(ValueError, match="ne sont pas ceux"):
        migration.ecrire_rapport_correction_avoir(
            chemins,
            "2026-01-15",
            identifiant=identifiant,
            avant=(0, 0, 0),
            apres=(999, 999, 999),
            destination=chemins.base_db.parent.parent / "RAPPORT_MIGRATION.txt",
        )

    identifiant_negatif = base.enregistrer(avoir.model_copy(update={"numero_facture": "AV-2"}), "2" * 64, "test", "avoir2.pdf")
    _rendre_negatif(chemins, identifiant_negatif)
    with pytest.raises(ValueError, match="encore absente"):
        migration.ecrire_rapport_correction_avoir(
            chemins,
            "2026-01-15",
            identifiant=identifiant,
            avant=(0, 0, 0),
            apres=(50, 10, 60),
            destination=chemins.base_db.parent.parent / "RAPPORT_MIGRATION.txt",
        )


def test_migration_ecrire_base_illisible(
    chemins: Chemins, tmp_path: Path
) -> None:
    chemins.base_db.write_bytes(b"pas une base sqlite")
    destination = migration.ecrire(chemins, chemin=tmp_path / "RAPPORT_MIGRATION.txt")
    assert "ERREUR" in destination.read_text(encoding="utf-8")


def test_migration_ecrire_refuse_avoir_deja_corrige(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path
) -> None:
    base.enregistrer(avoir, "6" * 64, "test", "avoir.pdf")
    with pytest.raises(RuntimeError, match="deja corrige"):
        migration.ecrire(chemins, chemin=tmp_path / "RAPPORT_TEST_MIGRATION.txt")


# ---------------------------------------------------------------------------
# reinitialisation
# ---------------------------------------------------------------------------


def _isoler_config(reinitialisation_module: object, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> tuple[Path, Path, Path]:
    config = tmp_path / "config_source"
    data = tmp_path / "data_source"
    logs = tmp_path / "logs_source"
    config.mkdir()
    data.mkdir()
    logs.mkdir()
    monkeypatch.setattr(reinitialisation, "CONFIG_DIR", config)
    monkeypatch.setattr(reinitialisation, "DATA_DIR", data)
    # Les journaux ne sont plus recopies : ils peuvent contenir des secrets.
    return config, data, logs


def test_reinitialisation_sauvegarder_et_vider(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    config, data, logs = _isoler_config(reinitialisation, tmp_path, monkeypatch)
    (config / "fournisseurs.json").write_text("{}", encoding="utf-8")
    (data / "gmail_vus.json").write_text("{}", encoding="utf-8")
    (logs / "pipeline.log").write_text("log", encoding="utf-8")
    base.enregistrer(avoir, "7" * 64, "test", "avoir.pdf")
    (chemins.entree / "facture.pdf").write_bytes(b"%PDF")
    (chemins.archives / "ACME").mkdir()
    (chemins.archives / "ACME" / "archive.pdf").write_bytes(b"%PDF")
    chemins.suivi_xlsx.write_bytes(b"xlsx")
    chemins.tva_xlsx.write_bytes(b"xlsx")

    dossier, copies = reinitialisation.sauvegarder(chemins, tmp_path / "sauvegardes")
    assert dossier.is_dir()
    assert copies > 0
    assert (dossier / "base" / "factures.db").is_file()
    assert (dossier / "entree_factures" / "facture.pdf").is_file()
    assert (dossier / "MANIFESTE.json").is_file()

    fichiers = [chemins.entree / "facture.pdf"]
    assert reinitialisation._vider(chemins.entree) == []
    assert not fichiers[0].exists()
    assert reinitialisation._compter_fichiers(chemins.entree) == 0
    assert reinitialisation._compter_fichiers_source(tmp_path / "absent") == 0


def test_reinitialisation_sauvegarde_base_absente(
    chemins: Chemins, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _isoler_config(reinitialisation, tmp_path, monkeypatch)
    chemins.base_db.unlink(missing_ok=True)
    with pytest.raises(RuntimeError, match="base"):
        reinitialisation.sauvegarder(chemins, tmp_path / "sauvegardes")


def test_reinitialisation_complete(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    config, data, logs = _isoler_config(reinitialisation, tmp_path, monkeypatch)
    (config / "fournisseurs.json").write_text("{}", encoding="utf-8")
    (data / "gmail_vus.json").write_text("{}", encoding="utf-8")
    (data / "gmail_mails_ignores.json").write_text("[]", encoding="utf-8")
    (data / "gmail_mails_ignores_curseurs.json").write_text("{}", encoding="utf-8")
    (data / "outlook_mails_ignores.json").write_text("[]", encoding="utf-8")
    (logs / "pipeline.log").write_text("log", encoding="utf-8")
    base.enregistrer(avoir, "8" * 64, "test", "avoir.pdf")
    (chemins.entree / "facture.pdf").write_bytes(b"%PDF")
    (chemins.comptable / "factures").mkdir(parents=True, exist_ok=True)
    (chemins.comptable / "factures" / "copie.pdf").write_bytes(b"%PDF")

    resultat = reinitialisation.reinitialiser(chemins, tmp_path / "sauvegardes")
    assert resultat["factures_effacees"] == 1
    assert BaseFactures(chemins.base_db).compter() == 0
    assert not (chemins.entree / "facture.pdf").exists()
    assert not (data / "gmail_vus.json").exists()
    assert not (data / "gmail_mails_ignores.json").exists()
    assert not (data / "gmail_mails_ignores_curseurs.json").exists()
    assert not (data / "outlook_mails_ignores.json").exists()
    assert Path(resultat["dossier"]).is_dir()
    assert resultat["fichiers"] > 0


def test_reinitialisation_avertissements(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    config, data, _logs = _isoler_config(reinitialisation, tmp_path, monkeypatch)
    base.enregistrer(avoir, "9" * 64, "test", "avoir.pdf")
    (data / "gmail_vus.json").mkdir()
    monkeypatch.setattr(
        reinitialisation.excel_manager,
        "synchroniser",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("Excel")),
    )
    monkeypatch.setattr(
        reinitialisation.export_comptable,
        "preparer",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("comptable")),
    )
    resultat = reinitialisation.reinitialiser(chemins, tmp_path / "sauvegardes")
    assert resultat["avertissements"]
    assert any("mémoire" in avertissement for avertissement in resultat["avertissements"])
    assert config.is_dir()


def test_reinitialisation_copies_et_erreurs(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "source"
    source.mkdir()
    (source / "fichier.txt").write_text("x", encoding="utf-8")
    monkeypatch.setattr(
        reinitialisation.shutil,
        "copytree",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("copie")),
    )
    reinitialisation._copier_dossier(source, tmp_path / "destination")
    monkeypatch.setattr(
        reinitialisation.shutil,
        "copy2",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("copie")),
    )
    reinitialisation._copier_fichier(source / "fichier.txt", tmp_path / "destination" / "x.txt")

    monkeypatch.setattr(
        reinitialisation.shutil,
        "rmtree",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("suppression")),
    )
    dossier = tmp_path / "a_vider"
    dossier.mkdir()
    (dossier / "enfant").mkdir()
    assert reinitialisation._vider(dossier)

    original_rglob = Path.rglob
    monkeypatch.setattr(
        Path,
        "rglob",
        lambda self, pattern: (_ for _ in ()).throw(OSError("lecture")),
    )
    try:
        assert reinitialisation._compter_fichiers(tmp_path) == 0
        assert reinitialisation._compter_fichiers_source(tmp_path) == 0
    finally:
        monkeypatch.setattr(Path, "rglob", original_rglob)


def test_reinitialisation_sauvegarde_invalide(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _isoler_config(reinitialisation, tmp_path, monkeypatch)
    base.enregistrer(avoir, "a" * 64, "test", "avoir.pdf")
    monkeypatch.setattr(
        reinitialisation.sauvegarde,
        "verifier_manifeste",
        lambda _dossier: (False, "manifeste casse"),
    )
    with pytest.raises(RuntimeError, match="incomplète"):
        reinitialisation.sauvegarder(chemins, tmp_path / "sauvegardes")


def test_correction_ventilation_et_verifier_sauvegarde(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    assert correction_avoir._ventilation({"ventilation_json": "pas json"}) == []
    assert correction_avoir._ventilation({"ventilation_json": "{}"}) == []
    assert correction_avoir._ventilation({"ventilation_json": '[{"a": 1}, 2]'}) == [{"a": 1}]

    identifiant = base.enregistrer(avoir, "b" * 64, "test", "avoir.pdf")
    _rendre_negatif(chemins, identifiant)
    proposition = correction_avoir.proposer(chemins, identifiant)
    monkeypatch.setattr(sauvegarde, "verifier_manifeste", lambda _dossier: (True, ""))

    dossier = _sauvegarde_valide(chemins, tmp_path)
    (dossier / "factures.db.enc").write_bytes(b"pas une sauvegarde chiffree")
    with pytest.raises(ValueError, match="illisible"):
        correction_avoir._verifier_sauvegarde(proposition, dossier)

    dossier = _sauvegarde_valide(chemins, tmp_path)
    _modifier_base_sauvegardee(dossier, "DELETE FROM factures")
    with pytest.raises(ValueError, match="ligne"):
        correction_avoir._verifier_sauvegarde(proposition, dossier)

    dossier = _sauvegarde_valide(chemins, tmp_path)
    _modifier_base_sauvegardee(
        dossier,
        "UPDATE factures SET montant_ttc = 120 WHERE id = ?",
        (identifiant,),
    )
    with pytest.raises(ValueError, match="exactement"):
        correction_avoir._verifier_sauvegarde(proposition, dossier)


def test_correction_instantane_restauration_en_erreur(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    fichier = tmp_path / "f.txt"
    fichier.write_text("x", encoding="utf-8")
    instantane = correction_avoir._InstantaneFichiers([fichier], racine=tmp_path / "snap")
    monkeypatch.setattr(
        correction_avoir._InstantaneFichiers,
        "_restaurer_fichier",
        staticmethod(lambda *_a, **_k: (_ for _ in ()).throw(OSError("restauration"))),
    )
    erreurs = instantane.restaurer()
    assert erreurs and "restauration" in erreurs[0]

    dossier_source = tmp_path / "dossier_source"
    dossier_source.mkdir()
    (dossier_source / "x").write_text("x", encoding="utf-8")
    instantane_dossier = correction_avoir._InstantaneFichiers(
        [dossier_source], racine=tmp_path / "snap2"
    )
    monkeypatch.setattr(
        correction_avoir.shutil,
        "copytree",
        lambda *_a, **_k: (_ for _ in ()).throw(OSError("dossier")),
    )
    erreurs = instantane_dossier.restaurer()
    assert erreurs


def test_correction_appliquer_journal_en_erreur(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    identifiant = base.enregistrer(avoir, "c" * 64, "test", "avoir.pdf")
    _rendre_negatif(chemins, identifiant)
    dossier = _sauvegarde_valide(chemins, tmp_path)

    class InstantaneEnPanne:
        def __init__(self, *_args: object, **_kwargs: object) -> None:
            raise OSError("instantane")

    monkeypatch.setattr(correction_avoir, "_InstantaneFichiers", InstantaneEnPanne)
    with pytest.raises(OSError, match="instantane"):
        correction_avoir.appliquer(
            chemins,
            dossier,
            identifiant=identifiant,
            confirmation="JE_CONFIRME",
            destination_rapport=tmp_path / "RAPPORT_MIGRATION.txt",
        )
    assert base.obtenir(identifiant).montant_ttc == 120.0


def test_correction_reprendre_journaux_invalides(
    chemins: Chemins, base: BaseFactures, avoir: FactureExtraite, tmp_path: Path
) -> None:
    identifiant = base.enregistrer(avoir, "d" * 64, "test", "avoir.pdf")
    _rendre_negatif(chemins, identifiant)
    racine = correction_avoir._journal_root(chemins)
    racine.mkdir(parents=True, exist_ok=True)
    base_valide = {
        "version": correction_avoir.JOURNAL_VERSION,
        "etat": "preparee",
        "base_db": str(Path(chemins.base_db).resolve()),
        "ligne": correction_avoir._ligne_journal(correction_avoir._ligne(chemins, identifiant)),
        "rapport": str((tmp_path / "RAPPORT_MIGRATION.txt").resolve()),
        "fichiers": [
            {"cible": str(Path(chemins.suivi_xlsx).resolve()), "present": False, "copie": ""},
            {"cible": str(Path(chemins.tva_xlsx).resolve()), "present": False, "copie": ""},
            {"cible": str(Path(chemins.comptable).resolve()), "present": False, "copie": ""},
        ],
    }
    variantes = [
        {**base_valide, "version": 0},
        {**base_valide, "base_db": str((tmp_path / "autre.db").resolve())},
        {**base_valide, "etat": "inconnu"},
        {**base_valide, "ligne": "invalide"},
        {**base_valide, "fichiers": "invalide"},
        {**base_valide, "rapport": str((tmp_path.parent / "RAPPORT_MIGRATION.txt").resolve())},
        {**base_valide, "rapport": str((tmp_path / "autre.txt").resolve())},
        {**base_valide, "fichiers": [{"cible": "/tmp/hors-projet", "present": False, "copie": ""}]},
    ]
    for index, donnees in enumerate(variantes):
        dossier = racine / f"invalide-{index}"
        dossier.mkdir()
        (dossier / "journal.json").write_text(json.dumps(donnees), encoding="utf-8")
        with pytest.raises(correction_avoir.RecuperationImpossible):
            correction_avoir.reprendre(chemins)
        import shutil as _shutil
        _shutil.rmtree(dossier, ignore_errors=True)
