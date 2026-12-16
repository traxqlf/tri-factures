"""Tests unitaires du cœur métier, sans interface ni réseau."""

from __future__ import annotations

import json
import os
import sqlite3
import stat
from pathlib import Path

import pytest
from openpyxl import load_workbook
from pypdf import PdfWriter

from src import (
    corrections,
    doublons,
    ecriture_atomique,
    excel_manager,
    export_comptable,
    fichiers,
    gmail_fetcher,
    normalisation,
    outlook_fetcher,
    permissions,
    relances,
    sauvegarde,
    securite_chemins,
    settings,
    verrou,
)
from src.config import RACINE, Chemins, date_plancher
from src.database import BaseFactures, DoublonDetecte, FactureEnBase
from src.extractor import FactureExtraite, LigneTVA


def _pdf_valide(chemin: Path) -> Path:
    """Ecrit un PDF lisible minimal (une page blanche)."""
    chemin.parent.mkdir(parents=True, exist_ok=True)
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    with chemin.open("wb") as flux:
        redacteur.write(flux)
    return chemin


# ---------------------------------------------------------------------------
# Normalisation et configuration
# ---------------------------------------------------------------------------


def test_normalisation_fournisseur_et_alias() -> None:
    assert normalisation.normaliser_fournisseur("BIHR SAS") == "BIHR"
    assert normalisation.normaliser_fournisseur("  bîhr   Europe ") == "BIHR"
    assert normalisation.normaliser_fournisseur("") == "INCONNU"
    assert normalisation.normaliser_fournisseur("Société Générale") == "SOCIETE GENERALE"
    assert normalisation.normaliser_fournisseur("ACME SARL") == "ACME"


def test_identite_fournisseur_et_meme_entite() -> None:
    assert normalisation.identite_fournisseur("ACME SAS") == "ACME SAS"
    assert normalisation.identite_fournisseur("ACME SARL") == "ACME SARL"
    assert normalisation.identite_fournisseur("BIHR SAS") == "BIHR"
    assert normalisation.meme_entite("ACME SAS", "ACME SARL") is False
    assert normalisation.meme_entite("ACME", "ACME SAS") is True
    assert normalisation.meme_entite("BIHR SAS", "BIHR Europe") is True


def test_isolement_des_tests(tmp_path: Path) -> None:
    assert Path(verrou.DATA_DIR).is_relative_to(tmp_path)
    assert Path(sauvegarde.SAUVEGARDES_DIR).is_relative_to(tmp_path)
    assert Path(sauvegarde.CONFIG_DIR).is_relative_to(tmp_path)
    assert Path(doublons.FICHIER_ECARTES).is_relative_to(tmp_path)
    assert Path(relances.FICHIER_ECARTES).is_relative_to(tmp_path)
    assert Path(outlook_fetcher.FICHIER_DOSSIERS).is_relative_to(tmp_path)
    assert Path(outlook_fetcher.OUTLOOK_JETON).is_relative_to(tmp_path)
    assert Path(outlook_fetcher.chemin_mails_ignores()).is_relative_to(tmp_path)
    assert Path(gmail_fetcher.chemin_mails_ignores()).is_relative_to(tmp_path)


def test_cle_numero_et_slug() -> None:
    assert normalisation.cle_numero("FA-2026-001") == normalisation.cle_numero("fa 2026 001")
    assert normalisation.cle_numero("É-42") == "E42"
    assert normalisation.slug_fichier("Été / 2026") == "ETE_2026"
    assert normalisation.slug_fichier("***") == "INCONNU"
    assert normalisation.nettoyer_brut("A & B, SAS") == "A ET B SAS"


def test_date_plancher() -> None:
    assert date_plancher("2023-09") == "2023-09-01"
    assert date_plancher("") == ""
    assert date_plancher("2023") == ""
    assert date_plancher("1800-01") == ""
    assert date_plancher("2026-13") == ""


def test_reglages_aller_retour(tmp_path: Path) -> None:
    fichier = tmp_path / "app_settings.json"
    reglages = settings.Reglages(fichier)
    assert reglages.get("fournisseur_ia") == "gemini"
    reglages.definir("dossier_entree", str(tmp_path / "entree"))
    reglages.definir("inconnue", "ignore")
    reglages.definir_ia("claude", "sk-test-123456")
    reglages.definir_gmail("moi@example.com", "secret", True)
    reglages.definir_client_outlook("client-123")
    reglages.definir_recherche_depuis("2025-04")
    reglages.definir_tri_tva("total")
    reglages.noter_recherche(3)
    reglages.enregistrer()

    relu = settings.Reglages(fichier)
    assert relu.get("dossier_entree") == str(tmp_path / "entree")
    assert relu.get("inconnue", "defaut") == "defaut"
    assert relu.cle_pour() == "sk-test-123456"
    assert relu.gmail_identifiants() == ("moi@example.com", "secret")
    assert relu.gmail_connecte() is True
    assert relu.client_outlook() == "client-123"
    assert relu.recherche_depuis() == "2025-04"
    assert relu.tri_tva() == "total"
    assert relu.get("derniere_recherche_nombre") == "3"
    assert json.loads(fichier.read_text(encoding="utf-8"))["fournisseur_ia"] == "claude"
    if os.name != "nt":
        assert stat.S_IMODE(fichier.stat().st_mode) == 0o600


def test_reglages_invalides_et_oublier(tmp_path: Path) -> None:
    fichier = tmp_path / "settings.json"
    fichier.write_text("{invalide", encoding="utf-8")
    reglages = settings.Reglages(fichier)
    assert reglages.get("fournisseur_ia") == "gemini"
    reglages.definir_recherche_depuis("pas une date")
    assert reglages.recherche_depuis() == "2023-09"
    reglages.definir_tri_tva("inconnu")
    assert reglages.tri_tva() == "date"
    reglages.definir_gmail("a@b.fr", "mdp", True)
    reglages.oublier_gmail()
    assert reglages.gmail_connecte() is False
    assert reglages.get("gmail_adresse") == ""
    reglages.effacer_derniere_recherche()
    assert reglages.get("derniere_recherche") == ""
    reglages.definir_boite_active("inconnue", True)
    assert reglages.boite_active("inconnue") is False


def test_reglages_chemins_et_etat(tmp_path: Path) -> None:
    fichier = tmp_path / "settings.json"
    reglages = settings.Reglages(fichier)
    reglages.definir("dossier_entree", str(tmp_path / "entree"))
    reglages.definir("dossier_archives", str(tmp_path / "archives"))
    reglages.definir("fichier_suivi_excel", str(tmp_path / "data" / "suivi.xlsx"))
    reglages.definir("fichier_tva_excel", str(tmp_path / "data" / "tva.xlsx"))
    reglages.definir("dossier_comptable", str(tmp_path / "comptable"))
    reglages.definir("cle_api", "1234567890")
    chemins = reglages.chemins()
    assert chemins.entree == tmp_path / "entree"
    etat = reglages.etat_interface()
    assert etat["cle_enregistree"] is True
    assert etat["cle_masquee"].endswith("7890")
    assert etat["dossier_entree"] == str(tmp_path / "entree")
    assert etat["dossier_copie_sauvegardes"] == ""
    assert reglages.copie_sauvegardes() is None
    copie = tmp_path / "copie"
    copie.mkdir()
    reglages.definir("dossier_copie_sauvegardes", str(copie))
    assert reglages.copie_sauvegardes() == copie
    assert reglages.chemins().copie_sauvegardes == copie
    assert reglages.etat_interface()["dossier_copie_sauvegardes"] == str(copie)


# ---------------------------------------------------------------------------
# Base SQLite
# ---------------------------------------------------------------------------


def test_base_enregistrement_et_doublons(base: BaseFactures, facture: FactureExtraite) -> None:
    identifiant = base.enregistrer(facture, "a" * 64, "test", "facture.pdf")
    assert identifiant > 0
    assert base.compter() == 1
    assert base.existe_sha256("a" * 64)
    assert base.existe_cle("ACME", "F 2026 001")
    with pytest.raises(DoublonDetecte, match="SHA-256"):
        base.enregistrer(facture, "a" * 64, "test", "facture.pdf")
    with pytest.raises(DoublonDetecte):
        base.enregistrer(facture, "b" * 64, "test", "facture.pdf")


def test_base_ne_confond_pas_les_entites_juridiques(
    base: BaseFactures, facture: FactureExtraite
) -> None:
    sas = facture.model_copy(update={"fournisseur_brut": "ACME SAS"})
    sarl = facture.model_copy(update={"fournisseur_brut": "ACME SARL"})
    id_sas = base.enregistrer(sas, "1" * 64, "test", "sas.pdf")
    id_sarl = base.enregistrer(sarl, "2" * 64, "test", "sarl.pdf")
    assert base.compter() == 2
    assert base.facture_par_entite("ACME SAS", "F-2026-001").id == id_sas
    assert base.facture_par_entite("ACME SARL", "F-2026-001").id == id_sarl
    with pytest.raises(DoublonDetecte):
        base.enregistrer(sas, "3" * 64, "test", "sas-2.pdf")
    with pytest.raises(DoublonDetecte):
        base.enregistrer(sarl, "4" * 64, "test", "sarl-2.pdf")


def test_base_migre_une_ancienne_table(tmp_path: Path) -> None:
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
    facture = base.toutes_les_factures()[0]
    assert facture.fournisseur_brut == "ACME"
    assert facture.numero_facture == "F-1"
    assert facture.facture_origine_id is None

    # La migration autorise ensuite un avoir portant le meme numero.
    avoir = FactureExtraite(
        type_document="avoir",
        fournisseur_brut="ACME",
        numero_facture="F-1",
        date_facture="2026-02-01",
        montant_ht=50.0,
        ventilation_tva=[LigneTVA(taux=20.0, base_ht=50.0, montant_tva=10.0)],
        montant_tva_total=10.0,
        montant_ttc=60.0,
        est_un_avoir=True,
    )
    base.enregistrer(avoir, "b" * 64, "test", "avoir.pdf")
    assert base.compter() == 2
    assert base.facture_par_entite("ACME", "F-1", "FACTURE").id == facture.id
    assert base.facture_par_entite("ACME", "F-1", "AVOIR").numero_facture == "F-1"


def test_base_avoir_et_ventilation(base: BaseFactures, avoir: FactureExtraite) -> None:
    base.enregistrer(avoir, "c" * 64, "test", "avoir.pdf")
    ligne = base.toutes_les_factures()[0]
    assert ligne.type == "AVOIR"
    assert ligne.montant_ttc == 60.0
    assert ligne.ventilation[0]["base_ht"] == 50.0
    ventilation = list(base.iter_ventilation())
    assert ventilation == [("2026-02", 20.0, -50.0, -10.0)]


def test_base_avoir_et_facture_peuvent_partager_un_numero(
    base: BaseFactures, facture: FactureExtraite, avoir: FactureExtraite
) -> None:
    id_facture = base.enregistrer(facture, "a" * 64, "test", "facture.pdf")
    meme_numero = avoir.model_copy(update={"numero_facture": facture.numero_facture})
    id_avoir = base.enregistrer(
        meme_numero, "b" * 64, "test", "avoir.pdf", facture_origine_id=id_facture
    )
    assert base.compter() == 2
    assert base.facture_par_entite("ACME SARL", facture.numero_facture, "FACTURE").id == id_facture
    assert base.facture_par_entite("ACME SARL", facture.numero_facture, "AVOIR").id == id_avoir
    assert base.facture_origine("ACME SARL", facture.numero_facture).id == id_facture
    with pytest.raises(DoublonDetecte):
        base.enregistrer(meme_numero, "c" * 64, "test", "avoir-2.pdf")


def test_base_lie_un_avoir_a_sa_facture_d_origine(
    base: BaseFactures, facture: FactureExtraite, avoir: FactureExtraite
) -> None:
    id_facture = base.enregistrer(facture, "a" * 64, "test", "facture.pdf")
    id_avoir = base.enregistrer(
        avoir, "b" * 64, "test", "avoir.pdf", facture_origine_id=id_facture
    )
    assert base.facture_origine("ACME SARL", "F 2026 001").id == id_facture
    assert base.facture_origine("ACME SAS", "F-2026-001") is None
    assert base.facture_origine("ACME SARL", "AV-2026-001") is None
    assert base.facture_origine("ACME SARL", "F-2026-999") is None
    assert base.avoirs_lies(id_facture) == [base.obtenir(id_avoir)]
    assert base.obtenir(id_avoir).facture_origine_id == id_facture
    assert base.obtenir(id_facture).facture_origine_id is None

    # Une facture ne garde jamais de facture d'origine.
    facture_liee = facture.model_copy(update={"numero_facture": "F-2026-002"})
    id_seconde = base.enregistrer(
        facture_liee,
        "c" * 64,
        "test",
        "facture2.pdf",
        facture_origine_id=id_facture,
    )
    assert base.obtenir(id_seconde).facture_origine_id is None
    assert base.avoirs_lies(id_seconde) == []


def test_base_correction_et_suppression(base: BaseFactures, facture: FactureExtraite) -> None:
    identifiant = base.enregistrer(facture, "d" * 64, "test", "facture.pdf")
    base.definir_archive(identifiant, "archives/ACME/facture.pdf")
    assert base.obtenir(identifiant).fichier_archive.endswith("facture.pdf")
    base.mettre_a_jour(
        identifiant,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-2026-002",
        date_facture="2026-01-20",
        type_facture="FACTURE",
        montant_ht=200,
        montant_tva_total=40,
        montant_ttc=240,
        ventilation=[{"taux": 20, "base_ht": 200, "montant_tva": 40}],
    )
    assert base.obtenir(identifiant).montant_ttc == 240
    base.enregistrer(
        FactureExtraite(
            fournisseur_brut="ACME SARL",
            numero_facture="F-2026-003",
            date_facture="2026-01-21",
            montant_ht=10,
            montant_tva_total=2,
            montant_ttc=12,
            est_un_avoir=False,
        ),
        "3" * 64,
        "test",
        "autre.pdf",
    )
    with pytest.raises(DoublonDetecte):
        base.mettre_a_jour(
            identifiant,
            fournisseur="ACME",
            fournisseur_normalise="ACME",
            numero_facture="F-2026-003",
            date_facture="2026-01-20",
            type_facture="FACTURE",
            montant_ht=1,
            montant_tva_total=0,
            montant_ttc=1,
            ventilation=[],
        )
    assert base.supprimer(identifiant) is True
    assert base.supprimer(identifiant) is False
    assert base.obtenir(identifiant) is None


# ---------------------------------------------------------------------------
# Fichiers et écriture atomique
# ---------------------------------------------------------------------------


def test_noms_et_chemins_archives(tmp_path: Path) -> None:
    assert fichiers.nettoyer_segment("Société Générale !") == "SOCIETE_GENERALE"
    nom = fichiers.nom_archive("2026-01-15", "ACME SARL", "FA/001")
    assert nom == "2026-01-15_ACME_SARL_FA_001.pdf"
    premier = tmp_path / "facture.pdf"
    premier.write_bytes(b"x")
    assert fichiers.chemin_libre(tmp_path, "facture.pdf").name == "facture__2.pdf"
    assert fichiers.resoudre_archive("", tmp_path) is None
    assert fichiers.resoudre_archive(str(premier), tmp_path) == premier
    assert fichiers.resoudre_archive("archives/facture.pdf", tmp_path).name == "facture.pdf"


def test_ecriture_atomique(tmp_path: Path) -> None:
    destination = tmp_path / "dossier" / "note.txt"
    ecriture_atomique.ecrire_texte(destination, "bonjour")
    assert destination.read_text(encoding="utf-8") == "bonjour"
    source = tmp_path / "source.bin"
    source.write_bytes(b"abc")
    copie = tmp_path / "copie.bin"
    ecriture_atomique.copier_fichier(source, copie)
    assert copie.read_bytes() == b"abc"
    with pytest.raises(RuntimeError):
        with ecriture_atomique.fichier_temporaire(tmp_path / "echec.txt") as temporaire:
            temporaire.write_text("partiel", encoding="utf-8")
            raise RuntimeError("panne")
    assert not (tmp_path / "echec.txt").exists()


def test_securite_chemins(tmp_path: Path) -> None:
    assert securite_chemins.est_dans(tmp_path / "a", tmp_path)
    securite_chemins.verifier_fichier_travail(tmp_path / "factures.db", "base")
    with pytest.raises(securite_chemins.CheminDangereux):
        securite_chemins.verifier_dossier_vidage(RACINE)
    with pytest.raises(securite_chemins.CheminDangereux):
        securite_chemins.verifier_dossier_sauvegarde(Path.home())


# ---------------------------------------------------------------------------
# Excel et dossier comptable
# ---------------------------------------------------------------------------


def test_excel_suivi_et_tva(base: BaseFactures, facture: FactureExtraite, tmp_path: Path) -> None:
    base.enregistrer(facture, "e" * 64, "test", "facture.pdf")
    factures = base.toutes_les_factures()
    suivi = excel_manager.ecrire_suivi_factures(factures, tmp_path / "suivi.xlsx")
    classeur = load_workbook(suivi)
    assert classeur.sheetnames == ["Suivi factures"]
    assert classeur["Suivi factures"].max_row >= 2
    tva = excel_manager.ecrire_calcul_tva(base, tmp_path / "tva.xlsx")
    tva_classeur = load_workbook(tva)
    assert "Calcul TVA" in tva_classeur.sheetnames
    assert "Detail" in tva_classeur.sheetnames


def test_export_comptable_comptes_tva_stricts() -> None:
    assert export_comptable.compte_tva(20.0) == "445660"
    assert export_comptable.compte_tva(5.5) == "445662"
    assert export_comptable.compte_tva(8.5) is None
    taux_inconnu = FactureEnBase(
        id=1,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-8",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=8.5,
        montant_ttc=108.5,
        ventilation=[{"taux": 8.5, "base_ht": 100.0, "montant_tva": 8.5}],
        source="test",
        fichier_archive="",
    )
    with pytest.raises(ValueError, match="compte comptable"):
        export_comptable.ecritures_des_factures([taux_inconnu])

    sans_ventilation = FactureEnBase(
        id=2,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-9",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=20.0,
        montant_ttc=120.0,
        ventilation=[],
        source="test",
        fichier_archive="",
    )
    with pytest.raises(ValueError, match="Ventilation TVA absente"):
        export_comptable.ecritures_des_factures([sans_ventilation])

    centime_sans_ventilation = FactureEnBase(
        id=4,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-11",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=0.01,
        montant_ttc=100.01,
        ventilation=[],
        source="test",
        fichier_archive="",
    )
    with pytest.raises(ValueError, match="Ventilation TVA absente"):
        export_comptable.ecritures_des_factures([centime_sans_ventilation])

    centime_sans_detail = FactureEnBase(
        id=5,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-12",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=0.01,
        montant_ttc=100.01,
        ventilation=[{"taux": 20.0, "base_ht": 100.0, "montant_tva": 0.0}],
        source="test",
        fichier_archive="",
    )
    with pytest.raises(ValueError, match="Ventilation TVA incoh"):
        export_comptable.ecritures_des_factures([centime_sans_detail])

    exonere = FactureEnBase(
        id=3,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-10",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=0.0,
        montant_ttc=100.0,
        ventilation=[],
        source="test",
        fichier_archive="",
    )
    lignes = export_comptable.ecritures_des_factures([exonere])
    assert [ligne.compte for ligne in lignes] == ["606300", "401000"]


def test_export_refuse_une_somme_de_bases_fausse() -> None:
    facture = FactureEnBase(
        id=6,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-13",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=16.0,
        montant_ttc=116.0,
        ventilation=[
            {"taux": 20.0, "base_ht": 40.0, "montant_tva": 8.0},
            {"taux": 20.0, "base_ht": 40.0, "montant_tva": 8.0},
        ],
        source="test",
        fichier_archive="",
    )
    with pytest.raises(ValueError, match="somme des bases"):
        export_comptable.ecritures_des_factures([facture])


def test_export_refuse_un_calcul_base_taux_faux() -> None:
    facture = FactureEnBase(
        id=7,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-14",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=10.0,
        montant_ttc=110.0,
        ventilation=[{"taux": 20.0, "base_ht": 100.0, "montant_tva": 10.0}],
        source="test",
        fichier_archive="",
    )
    with pytest.raises(ValueError, match="Ventilation TVA 1 incohérente"):
        export_comptable.ecritures_des_factures([facture])


def test_export_accepte_une_ventilation_multi_taux() -> None:
    facture = FactureEnBase(
        id=8,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-15",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=16.0,
        montant_ttc=116.0,
        ventilation=[
            {"taux": 20.0, "base_ht": 60.0, "montant_tva": 12.0},
            {"taux": 10.0, "base_ht": 40.0, "montant_tva": 4.0},
        ],
        source="test",
        fichier_archive="",
    )
    lignes = export_comptable.ecritures_des_factures([facture])
    assert [ligne.compte for ligne in lignes] == [
        "606300",
        "445660",
        "445661",
        "401000",
    ]
    assert sum(ligne.debit for ligne in lignes) == 116.0
    assert sum(ligne.credit for ligne in lignes) == 116.0


def test_export_refuse_un_centime_de_base_en_trop() -> None:
    facture = FactureEnBase(
        id=9,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-16",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.01,
        montant_tva_total=20.0,
        montant_ttc=120.01,
        ventilation=[{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}],
        source="test",
        fichier_archive="",
    )
    with pytest.raises(ValueError, match="somme des bases"):
        export_comptable.ecritures_des_factures([facture])


def test_export_refuse_un_centime_de_taux_en_trop() -> None:
    facture = FactureEnBase(
        id=10,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-17",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=20.01,
        montant_ttc=120.01,
        ventilation=[{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.01}],
        source="test",
        fichier_archive="",
    )
    with pytest.raises(ValueError, match="Ventilation TVA 1 incohérente"):
        export_comptable.ecritures_des_factures([facture])


def test_export_refuse_un_ttc_incoherent() -> None:
    facture = FactureEnBase(
        id=14,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-21",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=20.0,
        montant_ttc=130.0,
        ventilation=[{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}],
        source="test",
        fichier_archive="",
    )
    with pytest.raises(ValueError, match="Contrôle mathématique"):
        export_comptable.ecritures_des_factures([facture])


def test_export_refuse_un_montant_au_dessus_de_la_limite() -> None:
    facture = FactureEnBase(
        id=11,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-18",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=20_000_000.0,
        montant_tva_total=4_000_000.0,
        montant_ttc=24_000_000.0,
        ventilation=[
            {"taux": 20.0, "base_ht": 20_000_000.0, "montant_tva": 4_000_000.0}
        ],
        source="test",
        fichier_archive="",
    )
    with pytest.raises(ValueError, match="supérieur"):
        export_comptable.ecritures_des_factures([facture])


def test_export_avoir_inverse_debit_et_credit() -> None:
    facture = FactureEnBase(
        id=12,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-19",
        date_facture="2026-01-15",
        type="AVOIR",
        montant_ht=100.0,
        montant_tva_total=20.0,
        montant_ttc=120.0,
        ventilation=[{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}],
        source="test",
        fichier_archive="",
    )
    lignes = export_comptable.ecritures_des_factures([facture])
    assert [(ligne.compte, ligne.debit, ligne.credit) for ligne in lignes] == [
        ("606300", 0.0, 100.0),
        ("445660", 0.0, 20.0),
        ("401000", 120.0, 0.0),
    ]


class _BaseFactice:
    def __init__(self, facture: FactureEnBase) -> None:
        self.facture = facture

    def toutes_les_factures(self) -> list[FactureEnBase]:
        return [self.facture]


def test_preparer_signale_une_ventilation_incoherente(chemins: Chemins) -> None:
    facture = FactureEnBase(
        id=13,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-20",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=16.0,
        montant_ttc=116.0,
        ventilation=[
            {"taux": 20.0, "base_ht": 40.0, "montant_tva": 8.0},
            {"taux": 20.0, "base_ht": 40.0, "montant_tva": 8.0},
        ],
        source="test",
        fichier_archive="",
    )

    resultat = export_comptable.preparer(_BaseFactice(facture), chemins)  # type: ignore[arg-type]
    assert resultat["ok"] is False
    assert resultat["avertissements"]
    with pytest.raises(ValueError, match="somme des bases"):
        export_comptable.preparer(_BaseFactice(facture), chemins, strict=True)  # type: ignore[arg-type]


def test_preparer_signale_un_ttc_incoherent(chemins: Chemins) -> None:
    facture = FactureEnBase(
        id=15,
        fournisseur="ACME",
        fournisseur_normalise="ACME",
        numero_facture="F-22",
        date_facture="2026-01-15",
        type="FACTURE",
        montant_ht=100.0,
        montant_tva_total=20.0,
        montant_ttc=130.0,
        ventilation=[{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}],
        source="test",
        fichier_archive="",
    )
    resultat = export_comptable.preparer(_BaseFactice(facture), chemins)  # type: ignore[arg-type]
    assert resultat["ok"] is False
    with pytest.raises(ValueError, match="Contrôle mathématique"):
        export_comptable.preparer(_BaseFactice(facture), chemins, strict=True)  # type: ignore[arg-type]


def test_export_comptable(base: BaseFactures, facture: FactureExtraite, chemins: Chemins) -> None:
    base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    chemins.creer()
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    resultat = export_comptable.preparer(base, chemins, strict=True)
    assert resultat["ok"] is True
    assert resultat["factures"] == 1
    assert (chemins.comptable / "ecritures_fec.txt").is_file()
    assert (chemins.comptable / "ecritures.csv").is_file()
    assert "ACME" in (chemins.comptable / "ecritures_fec.txt").read_text(encoding="utf-8")
    manifeste = json.loads(
        (chemins.comptable / export_comptable.MANIFESTE).read_text(encoding="utf-8")
    )
    assert isinstance(manifeste["date"], str) and manifeste["date"]
    assert manifeste["factures"] == 1
    assert manifeste["totaux"] == {
        "montant_ht": 100.0,
        "montant_tva": 20.0,
        "montant_ttc": 120.0,
        "debit": 120.0,
        "credit": 120.0,
    }
    entree_fec = next(
        entree
        for entree in manifeste["fichiers"]
        if entree["chemin"] == "ecritures_fec.txt"
    )
    assert entree_fec["sha256"] == export_comptable._sha256(
        chemins.comptable / "ecritures_fec.txt"
    )
    assert all(
        entree["chemin"] != export_comptable.MANIFESTE
        for entree in manifeste["fichiers"]
    )
    attendus = {
        chemin.relative_to(chemins.comptable).as_posix()
        for chemin in chemins.comptable.rglob("*")
        if chemin.is_file() and chemin.name != export_comptable.MANIFESTE
    }
    assert {entree["chemin"] for entree in manifeste["fichiers"]} == attendus
    for entree in manifeste["fichiers"]:
        assert entree["sha256"] == export_comptable._sha256(
            chemins.comptable / entree["chemin"]
        )


def test_export_signale_une_facture_sans_pdf_archive(
    base: BaseFactures, facture: FactureExtraite, chemins: Chemins
) -> None:
    base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    resultat = export_comptable.preparer(base, chemins, strict=True)
    assert resultat["ok"] is True
    assert any(
        "sans PDF archivé" in str(alerte)
        and facture.numero_facture in str(alerte)
        for alerte in resultat["avertissements"]
    )


def test_verifier_manifeste_signale_absent(tmp_path: Path) -> None:
    assert export_comptable._verifier_manifeste(tmp_path, [], []) == [
        "MANIFESTE.json absent"
    ]


def test_verifier_manifeste_refuse_un_dossier_melange(
    base: BaseFactures, facture: FactureExtraite, chemins: Chemins
) -> None:
    base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    export_comptable.preparer(base, chemins, strict=True)
    factures = base.toutes_les_factures()
    lignes = export_comptable.ecritures_des_factures(factures)
    dossier = chemins.comptable
    manifeste_chemin = dossier / export_comptable.MANIFESTE
    assert export_comptable._verifier_manifeste(dossier, factures, lignes) == []

    texte_manifeste = manifeste_chemin.read_text(encoding="utf-8")
    manifeste = json.loads(texte_manifeste)
    manifeste["totaux"]["montant_ttc"] = 0
    manifeste_chemin.write_text(
        json.dumps(manifeste, ensure_ascii=False), encoding="utf-8"
    )
    assert any(
        "total montant_ttc différent" in alerte
        for alerte in export_comptable._verifier_manifeste(dossier, factures, lignes)
    )

    manifeste_chemin.write_text(texte_manifeste, encoding="utf-8")
    (dossier / "ecritures_fec.txt").write_text("mauvais", encoding="utf-8")
    assert any(
        "empreinte différente (ecritures_fec.txt)" in alerte
        for alerte in export_comptable._verifier_manifeste(dossier, factures, lignes)
    )
    (dossier / "intrus.txt").write_text("intrus", encoding="utf-8")
    assert any(
        "fichier non inscrit (intrus.txt)" in alerte
        for alerte in export_comptable._verifier_manifeste(dossier, factures, lignes)
    )


def test_preparer_garde_ancien_dossier_si_manifeste_invalide(
    base: BaseFactures,
    facture: FactureExtraite,
    chemins: Chemins,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    chemins.comptable.mkdir(parents=True, exist_ok=True)
    (chemins.comptable / "ancien.txt").write_text("ancien", encoding="utf-8")

    def faux_manifeste(
        dossier: Path, _factures: object, _lignes: object
    ) -> None:
        (Path(dossier) / export_comptable.MANIFESTE).write_text("{}", encoding="utf-8")

    monkeypatch.setattr(export_comptable, "_ecrire_manifeste", faux_manifeste)
    resultat = export_comptable.preparer(base, chemins)
    assert resultat["ok"] is False
    assert any("MANIFESTE" in str(alerte) for alerte in resultat["avertissements"])
    assert (chemins.comptable / "ancien.txt").is_file()
    assert not (chemins.comptable / "ecritures_fec.txt").exists()
    with pytest.raises(ValueError, match="MANIFESTE"):
        export_comptable.preparer(base, chemins, strict=True)
    assert (chemins.comptable / "ancien.txt").is_file()


def test_preparer_garde_ancien_dossier_si_manifeste_non_ecrit(
    base: BaseFactures,
    facture: FactureExtraite,
    chemins: Chemins,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    chemins.comptable.mkdir(parents=True, exist_ok=True)
    (chemins.comptable / "ancien.txt").write_text("ancien", encoding="utf-8")

    def echec_manifeste(
        _dossier: Path, _factures: object, _lignes: object
    ) -> None:
        raise OSError("disque plein")

    monkeypatch.setattr(export_comptable, "_ecrire_manifeste", echec_manifeste)
    resultat = export_comptable.preparer(base, chemins)
    assert resultat["ok"] is False
    assert any("disque plein" in str(alerte) for alerte in resultat["avertissements"])
    assert (chemins.comptable / "ancien.txt").is_file()
    assert not (chemins.comptable / "ecritures_fec.txt").exists()
    with pytest.raises(OSError, match="disque plein"):
        export_comptable.preparer(base, chemins, strict=True)
    assert (chemins.comptable / "ancien.txt").is_file()


def test_preparer_recupere_ancien_dossier_apres_coupure(
    base: BaseFactures, facture: FactureExtraite, chemins: Chemins
) -> None:
    base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    ancien = chemins.comptable.with_name(
        f".{chemins.comptable.name}.ancien-coupure"
    )
    ancien.mkdir(parents=True, exist_ok=True)
    (ancien / "ancien.txt").write_text("ancien", encoding="utf-8")
    chemins.tva_xlsx.unlink()

    resultat = export_comptable.preparer(base, chemins)

    assert resultat["ok"] is False
    assert (chemins.comptable / "ancien.txt").is_file()
    assert not ancien.exists()


def test_preparer_garde_ancien_dossier_si_ecart(
    base: BaseFactures, facture: FactureExtraite, chemins: Chemins
) -> None:
    base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    chemins.creer()
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    chemins.comptable.mkdir(parents=True, exist_ok=True)
    (chemins.comptable / "ancien.txt").write_text("ancien", encoding="utf-8")
    chemins.tva_xlsx.unlink()

    resultat = export_comptable.preparer(base, chemins)

    assert resultat["ok"] is False
    assert any("Calcul TVA" in str(alerte) for alerte in resultat["avertissements"])
    assert (chemins.comptable / "ancien.txt").is_file()
    assert not (chemins.comptable / "ecritures_fec.txt").exists()
    with pytest.raises(ValueError, match="Calcul TVA"):
        export_comptable.preparer(base, chemins, strict=True)
    assert (chemins.comptable / "ancien.txt").is_file()


def test_verifier_fec_et_csv_refusent_un_ecart(
    base: BaseFactures, facture: FactureExtraite, tmp_path: Path
) -> None:
    base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    lignes = export_comptable.ecritures_des_factures(base.toutes_les_factures())
    fec = tmp_path / "ecritures_fec.txt"
    csv = tmp_path / "ecritures.csv"
    export_comptable.ecrire_fec(lignes, fec)
    export_comptable.ecrire_csv(lignes, csv)
    assert export_comptable._verifier_fec(fec, lignes) == []
    assert export_comptable._verifier_csv(csv, lignes) == []

    fec.write_text(
        fec.read_text(encoding="utf-8").replace("100,00", "99,00", 1),
        encoding="utf-8",
    )
    csv.write_text(
        csv.read_text(encoding="utf-8-sig").replace("100,00", "99,00", 1),
        encoding="utf-8-sig",
    )
    assert any("contenu différent" in alerte for alerte in export_comptable._verifier_fec(fec, lignes))
    assert any("contenu différent" in alerte for alerte in export_comptable._verifier_csv(csv, lignes))

    fec.write_text("mauvais", encoding="utf-8")
    csv.write_text("mauvais", encoding="utf-8")
    assert any("FEC" in alerte for alerte in export_comptable._verifier_fec(fec, lignes))
    assert any("CSV" in alerte for alerte in export_comptable._verifier_csv(csv, lignes))


def test_verifier_pdf_refuse_un_ecart(
    base: BaseFactures, facture: FactureExtraite, chemins: Chemins, tmp_path: Path
) -> None:
    source = _pdf_valide(chemins.archives / "ACME" / "facture.pdf")
    identifiant = base.enregistrer(
        facture, export_comptable._sha256(source), "test", "facture.pdf"
    )
    base.definir_archive(identifiant, "archives/ACME/facture.pdf")
    factures = base.toutes_les_factures()

    export = tmp_path / "export"
    copie = export / "factures" / "2026-01" / "facture.pdf"
    copie.parent.mkdir(parents=True)
    copie.write_bytes(source.read_bytes())
    assert export_comptable._verifier_pdf(export, factures, chemins) == []

    copie.write_bytes(b"%PDF different")
    assert any(
        "différent" in alerte
        for alerte in export_comptable._verifier_pdf(export, factures, chemins)
    )
    copie.unlink()
    assert any(
        "manquant" in alerte
        for alerte in export_comptable._verifier_pdf(export, factures, chemins)
    )
    (copie.parent / "en_trop.pdf").write_bytes(b"%PDF en trop")
    assert any(
        "en trop" in alerte
        for alerte in export_comptable._verifier_pdf(export, factures, chemins)
    )


def test_verifier_classeurs_refusent_un_ecart(
    base: BaseFactures, facture: FactureExtraite, chemins: Chemins
) -> None:
    base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    factures = base.toutes_les_factures()
    assert export_comptable._verifier_suivi(chemins.suivi_xlsx, factures) == []
    assert export_comptable._verifier_tva(chemins.tva_xlsx, factures) == []

    suivi = load_workbook(chemins.suivi_xlsx)
    suivi["Suivi factures"]["E2"] = 0
    suivi.save(chemins.suivi_xlsx)
    assert any(
        "montant" in alerte
        for alerte in export_comptable._verifier_suivi(chemins.suivi_xlsx, factures)
    )

    tva = load_workbook(chemins.tva_xlsx)
    tva["Detail"]["D2"] = 0
    tva["Calcul TVA"]["C2"] = 0
    tva.save(chemins.tva_xlsx)
    anomalies = export_comptable._verifier_tva(chemins.tva_xlsx, factures)
    assert any("base" in alerte for alerte in anomalies)
    assert any("formule" in alerte for alerte in anomalies)


def test_preparer_garde_ancien_dossier_si_fec_incoherent(
    base: BaseFactures,
    facture: FactureExtraite,
    chemins: Chemins,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    chemins.comptable.mkdir(parents=True, exist_ok=True)
    (chemins.comptable / "ancien.txt").write_text("ancien", encoding="utf-8")

    def faux_ecrire_fec(_lignes: object, chemin: Path) -> None:
        Path(chemin).write_text("mauvais", encoding="utf-8")

    monkeypatch.setattr(export_comptable, "ecrire_fec", faux_ecrire_fec)
    resultat = export_comptable.preparer(base, chemins)
    assert resultat["ok"] is False
    assert any("FEC" in str(alerte) for alerte in resultat["avertissements"])
    assert (chemins.comptable / "ancien.txt").is_file()
    assert not (chemins.comptable / "ecritures_fec.txt").exists()
    with pytest.raises(ValueError, match="FEC"):
        export_comptable.preparer(base, chemins, strict=True)
    assert (chemins.comptable / "ancien.txt").is_file()


def test_preparer_garde_ancien_dossier_si_pdf_incoherent(
    base: BaseFactures,
    facture: FactureExtraite,
    chemins: Chemins,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    identifiant = base.enregistrer(facture, "f" * 64, "test", "facture.pdf")
    source = chemins.archives / "ACME" / "facture.pdf"
    source.parent.mkdir(parents=True, exist_ok=True)
    source.write_bytes(b"%PDF source")
    base.definir_archive(identifiant, "archives/ACME/facture.pdf")
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    chemins.comptable.mkdir(parents=True, exist_ok=True)
    (chemins.comptable / "ancien.txt").write_text("ancien", encoding="utf-8")

    def faux_copier_pdf(
        _factures: object, _chemins: object, dossier: Path
    ) -> tuple[int, list[str]]:
        cible = Path(dossier) / "factures" / "2026-01" / "facture.pdf"
        cible.parent.mkdir(parents=True, exist_ok=True)
        cible.write_bytes(b"%PDF faux")
        return 1, []

    monkeypatch.setattr(export_comptable, "_copier_pdf", faux_copier_pdf)
    resultat = export_comptable.preparer(base, chemins)
    assert resultat["ok"] is False
    assert any("PDF différent" in str(alerte) for alerte in resultat["avertissements"])
    assert (chemins.comptable / "ancien.txt").is_file()
    assert not (chemins.comptable / "ecritures_fec.txt").exists()
    with pytest.raises(ValueError, match="PDF différent"):
        export_comptable.preparer(base, chemins, strict=True)
    assert (chemins.comptable / "ancien.txt").is_file()


@pytest.mark.parametrize("appel", [1, 2])
def test_remplacer_dossier_garde_ancien_si_permission(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, appel: int
) -> None:
    source = tmp_path / "nouveau"
    source.mkdir()
    (source / "nouveau.txt").write_text("nouveau", encoding="utf-8")
    cible = tmp_path / "comptable"
    cible.mkdir()
    (cible / "ancien.txt").write_text("ancien", encoding="utf-8")

    vrai_replace = os.replace
    appels = 0

    def replace_verrouille(src: Path, dst: Path) -> None:
        nonlocal appels
        appels += 1
        if appels == appel:
            raise PermissionError("fichier verrouillé")
        vrai_replace(src, dst)

    monkeypatch.setattr(export_comptable.os, "replace", replace_verrouille)
    with pytest.raises(PermissionError, match="verrouillé"):
        export_comptable._remplacer_dossier(source, cible)
    assert (cible / "ancien.txt").is_file()
    assert not (cible / "nouveau.txt").exists()


def test_remplacer_dossier_restaure_ancien_si_interruption(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = tmp_path / "nouveau"
    source.mkdir()
    (source / "nouveau.txt").write_text("nouveau", encoding="utf-8")
    cible = tmp_path / "comptable"
    cible.mkdir()
    (cible / "ancien.txt").write_text("ancien", encoding="utf-8")

    vrai_replace = os.replace
    appels = 0

    def replace_interrompu(src: Path, dst: Path) -> None:
        nonlocal appels
        appels += 1
        if appels == 2:
            raise KeyboardInterrupt
        vrai_replace(src, dst)

    monkeypatch.setattr(export_comptable.os, "replace", replace_interrompu)
    with pytest.raises(KeyboardInterrupt):
        export_comptable._remplacer_dossier(source, cible)
    assert (cible / "ancien.txt").is_file()
    assert not (cible / "nouveau.txt").exists()


def test_corrections_lecture_et_calcul(base: BaseFactures, facture: FactureExtraite) -> None:
    assert corrections.lire_montant("1 234,56 €") == 1234.56
    assert corrections.lire_montant("0") is None
    assert corrections.lire_montant("inconnu") is None
    assert corrections.lire_date("05/11/2026") == "2026-11-05"
    assert corrections.lire_date("2026-11-05") == "2026-11-05"
    assert corrections.lire_date("2026-13-01") is None
    base.enregistrer(facture, "1" * 64, "test", "facture.pdf")
    ligne = base.toutes_les_factures()[0]
    ht, tva, ventilation = corrections._nouveaux_montants(ligne, 240.0)
    assert ht == 200.0
    assert tva == 40.0
    assert ventilation[0]["base_ht"] == 200.0


def test_sauvegarde(chemins: Chemins, base: BaseFactures, facture: FactureExtraite, tmp_path: Path) -> None:
    base.enregistrer(facture, "2" * 64, "test", "facture.pdf")
    dossier, copies = sauvegarde.creer(chemins, tmp_path / "sauvegardes")
    assert dossier is not None
    assert copies >= 2
    assert (dossier / "factures.db.enc").is_file()
    assert not (dossier / "factures.db").exists()
    assert (dossier / "MANIFESTE.json").is_file()
    jour, nombre = sauvegarde.derniere(tmp_path / "sauvegardes")
    assert jour is not None
    assert nombre == copies + 1
    assert sauvegarde.verifier_manifeste(dossier)[0] is True


def test_permissions(tmp_path: Path) -> None:
    secret = tmp_path / ".env"
    secret.write_text("CLE=1\n", encoding="utf-8")
    permissions.proteger_chemin(secret, 0o600)
    if os.name != "nt":
        assert stat.S_IMODE(secret.stat().st_mode) == 0o600
    permissions.proteger_chemin(tmp_path / "absent", 0o600)
    permissions.proteger_arbre(tmp_path)
    assert secret.is_file()
