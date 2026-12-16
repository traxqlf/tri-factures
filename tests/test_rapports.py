"""Tests du rapport d'execution JSON d'un tri."""

from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path

import pytest

import tri_planifie
from src import rapports
from src.config import Chemins
from src.pipeline import Bilan


def test_construire_rapport_compte_chaque_fichier_et_garde_le_detail() -> None:
    bilan = Bilan()
    bilan.archives.extend(["archives/ACME/a.pdf", "archives/ACME/b.pdf"])
    bilan.doublons.append("doublon.pdf")
    bilan.a_verifier.append("inconnu.pdf")
    bilan.ecartes.append("devis.pdf")
    bilan.erreurs.append("casse.pdf")
    # Un avoir differe lu une fois mais pas encore classe compte en plus.
    bilan.fichiers_lus = 7
    bilan.total_ht = 100.004
    bilan.total_tva = 20.0
    bilan.total_ttc = 120.004
    bilan.avertissements.extend(["Gmail indisponible", "  "])
    bilan.arrete = True

    rapport = rapports.construire_rapport(
        bilan,
        3,
        moment=datetime(2026, 12, 15, 10, 30, tzinfo=timezone.utc),
    )

    assert rapport == {
        "numero_execution": 3,
        "date": "2026-12-15T10:30:00+00:00",
        "fichiers_lus": 7,
        "acceptes": 2,
        "doublons": 1,
        "a_verifier": 1,
        "a_valider": 0,
        "ecartes": 1,
        "erreurs": 1,
        "totaux": {"ht": 100.0, "tva": 20.0, "ttc": 120.0},
        "avertissements": ["Gmail indisponible"],
        "fichiers": {
            "acceptes": ["archives/ACME/a.pdf", "archives/ACME/b.pdf"],
            "doublons": ["doublon.pdf"],
            "a_verifier": ["inconnu.pdf"],
            "a_valider": [],
            "ecartes": ["devis.pdf"],
            "erreurs": ["casse.pdf"],
        },
        "arrete": True,
        "erreur": "",
    }


def test_construire_rapport_distingue_a_verifier_et_a_valider() -> None:
    bilan = Bilan()
    bilan.a_verifier.append("illisible.pdf")
    bilan.a_valider.append("attente.pdf")

    rapport = rapports.construire_rapport(
        bilan,
        1,
        moment=datetime(2026, 12, 15, 10, 30, tzinfo=timezone.utc),
    )

    assert rapport["a_verifier"] == 1
    assert rapport["a_valider"] == 1
    assert rapport["fichiers"]["a_verifier"] == ["illisible.pdf"]
    assert rapport["fichiers"]["a_valider"] == ["attente.pdf"]
    assert rapport["fichiers_lus"] == 2


def test_ecrire_rapport_cree_un_fichier_numerote_par_tri(
    tmp_path: Path,
) -> None:
    chemins = Chemins(base_db=tmp_path / "data" / "factures.db")
    premier_bilan = Bilan()
    premier_bilan.archives.append("archives/ACME/facture.pdf")
    premier_bilan.total_ht = 100.0
    premier_bilan.total_tva = 20.0
    premier_bilan.total_ttc = 120.0

    premier = rapports.ecrire_rapport(
        premier_bilan,
        chemins,
        moment=datetime(2026, 12, 15, 10, 30, tzinfo=timezone.utc),
    )

    assert premier == tmp_path / "data" / "rapports" / "execution_0001.json"
    donnees = json.loads(premier.read_text(encoding="utf-8"))
    assert donnees["numero_execution"] == 1
    assert donnees["date"] == "2026-12-15T10:30:00+00:00"
    assert donnees["fichiers_lus"] == 1
    assert donnees["acceptes"] == 1
    assert donnees["totaux"] == {"ht": 100.0, "tva": 20.0, "ttc": 120.0}
    assert donnees["erreur"] == ""

    deuxieme = rapports.ecrire_rapport(Bilan(), chemins)
    assert deuxieme == tmp_path / "data" / "rapports" / "execution_0002.json"
    donnees = json.loads(deuxieme.read_text(encoding="utf-8"))
    assert donnees["numero_execution"] == 2
    assert donnees["fichiers_lus"] == 0
    assert donnees["arrete"] is False


def test_numero_non_reutilise_apres_suppression_du_dernier_rapport(
    tmp_path: Path,
) -> None:
    chemins = Chemins(base_db=tmp_path / "data" / "factures.db")
    premier = rapports.ecrire_rapport(Bilan(), chemins)
    deuxieme = rapports.ecrire_rapport(Bilan(), chemins)
    assert (premier.name, deuxieme.name) == (
        "execution_0001.json",
        "execution_0002.json",
    )
    deuxieme.unlink()
    assert rapports.ecrire_rapport(Bilan(), chemins).name == "execution_0003.json"


def test_prochain_numero_ignore_les_autres_fichiers_et_compte_un_dossier(
    tmp_path: Path,
) -> None:
    dossier = tmp_path / "rapports"
    dossier.mkdir()
    assert rapports.prochain_numero(dossier) == 1
    assert rapports.prochain_numero(tmp_path / "absent") == 1
    (dossier / "notes.txt").write_text("x", encoding="utf-8")
    (dossier / "execution_abc.json").write_text("{}", encoding="utf-8")
    (dossier / "execution_0005.json").write_text("{}", encoding="utf-8")
    (dossier / "execution_0009.json").mkdir()
    assert rapports.prochain_numero(dossier) == 10
    (dossier / "compteur.txt").write_text("12\n", encoding="ascii")
    assert rapports.prochain_numero(dossier) == 13
    (dossier / "compteur.txt").write_text("pas un nombre", encoding="ascii")
    assert rapports.prochain_numero(dossier) == 10


def test_actualiser_rapport_ajoute_les_avertissements_sans_nouveau_numero(
    tmp_path: Path,
) -> None:
    chemins = Chemins(base_db=tmp_path / "data" / "factures.db")
    bilan = Bilan()
    chemin = rapports.ecrire_rapport(
        bilan,
        chemins,
        moment=datetime(2026, 12, 15, 10, 30, tzinfo=timezone.utc),
    )
    bilan.rapport_execution = chemin
    bilan.avertissements.append("Copie externe échouée.")

    actualise = rapports.actualiser_rapport(bilan, chemins)

    assert actualise == chemin
    assert [p.name for p in chemin.parent.glob("execution_*.json")] == [
        "execution_0001.json"
    ]
    donnees = json.loads(chemin.read_text(encoding="utf-8"))
    assert donnees["numero_execution"] == 1
    assert donnees["avertissements"] == ["Copie externe échouée."]

    autre = Bilan()
    autre.rapport_execution = tmp_path / "inconnu.txt"
    assert rapports.actualiser_rapport(autre, chemins).name == "execution_0002.json"
    assert rapports.actualiser_rapport(Bilan(), chemins).name == "execution_0003.json"


def test_tri_planifie_complete_le_rapport_avec_les_avertissements_de_copie(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    class ReglagesFactices:
        def boite_active(self, _nom: str) -> bool:
            return False

        def get(self, _cle: str, defaut: object = "") -> object:
            return defaut

        def cle_pour(self) -> str:
            return ""

        def recherche_depuis(self) -> str:
            return ""

        def chemins(self) -> Chemins:
            return chemins

    def faux_executer(**_kwargs: object) -> Bilan:
        bilan = Bilan()
        bilan.rapport_execution = rapports.ecrire_rapport(bilan, chemins)
        return bilan

    monkeypatch.setattr(tri_planifie, "configurer_journalisation", lambda: None)
    monkeypatch.setattr(tri_planifie, "charger_env", lambda: None)
    monkeypatch.setattr(tri_planifie, "Reglages", ReglagesFactices)
    monkeypatch.setattr(tri_planifie.pipeline, "executer", faux_executer)
    monkeypatch.setattr(
        tri_planifie.sauvegarde,
        "attendre_copies",
        lambda: [{"ok": False, "message": "Disque externe absent."}],
    )
    monkeypatch.setattr(tri_planifie.copies_numbers, "exporter", lambda _chemins: None)
    monkeypatch.setattr(
        tri_planifie.planificateur, "noter_resultat", lambda _bilan: None
    )
    monkeypatch.setattr(
        tri_planifie.planificateur, "notifier_resultat", lambda _bilan: None
    )

    code = tri_planifie.executer()

    assert code == 2
    rapport = json.loads(
        (chemins.base_db.with_name("rapports") / "execution_0001.json").read_text(
            encoding="utf-8"
        )
    )
    assert rapport["avertissements"] == ["Disque externe absent."]
