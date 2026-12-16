"""Tests de la validation humaine avant comptabilisation."""

from __future__ import annotations

from dataclasses import replace
from pathlib import Path

import pytest
from pypdf import PdfWriter

from src import pipeline, sauvegarde, tva, validation
from src.config import SEUIL_VALIDATION_HUMAINE, Chemins
from src.database import BaseFactures, DoublonDetecte, sha256_fichier
from src.extractor import FactureExtraite, LigneTVA


def _facture(**champs: object) -> FactureExtraite:
    valeurs: dict[str, object] = {
        "type_document": "facture",
        "fournisseur_brut": "ACME SARL",
        "numero_facture": "F-2026-100",
        "date_facture": "2026-01-15",
        "montant_ht": 100.0,
        "ventilation_tva": [LigneTVA(taux=20.0, base_ht=100.0, montant_tva=20.0)],
        "montant_tva_total": 20.0,
        "montant_ttc": 120.0,
        "est_un_avoir": False,
    }
    valeurs.update(champs)
    return FactureExtraite(**valeurs)  # type: ignore[arg-type]


def _facture_chere() -> FactureExtraite:
    return _facture(
        numero_facture="F-2026-500",
        montant_ht=2500.0,
        ventilation_tva=[
            LigneTVA(taux=20.0, base_ht=2500.0, montant_tva=500.0)
        ],
        montant_tva_total=500.0,
        montant_ttc=3000.0,
    )


def _traiter(
    chemins: Chemins,
    monkeypatch: pytest.MonkeyPatch,
    facture: FactureExtraite,
    nom: str = "facture.pdf",
    simulation: pipeline.Simulation | None = None,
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
        simulation=simulation,
    )
    return bilan


def test_facture_superieure_au_seuil_attend_validation(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    assert SEUIL_VALIDATION_HUMAINE == 2000.0
    bilan = _traiter(chemins, monkeypatch, _facture_chere())
    base = BaseFactures(chemins.base_db)

    assert bilan.a_verifier == []
    assert bilan.a_valider == ["facture.pdf"]
    assert bilan.archives == []
    assert bilan.doublons == []
    assert base.compter() == 0
    assert base.compter_a_valider() == 1
    assert (chemins.a_verifier / "facture.pdf").is_file()
    rapport = (chemins.a_verifier / "facture_ANOMALIE.txt").read_text("utf-8")
    assert "Seuil de validation humaine" in rapport
    assert "3 000,00" in rapport
    en_attente = base.factures_a_valider()[0]
    assert en_attente.fournisseur_brut == "ACME SARL"
    assert en_attente.fournisseur == "ACME"
    assert en_attente.numero_facture == "F-2026-500"
    assert en_attente.montant_ttc == 3000.0
    assert en_attente.type == "FACTURE"
    assert any("Montant élevé" in motif for motif in en_attente.motifs)
    assert Path(en_attente.fichier_archive).is_file()
    evenements = [evenement.message for evenement in bilan.evenements]
    assert any("Montant élevé" in message for message in evenements)
    assert any(evenement.a_valider for evenement in bilan.evenements)
    assert bilan.en_dict()["a_valider"] == 1
    assert bilan.en_dict()["a_verifier"] == 0


def test_facture_sous_le_seuil_reste_automatique(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    facture = _facture(
        numero_facture="F-2026-600",
        montant_ht=1000.0,
        ventilation_tva=[
            LigneTVA(taux=20.0, base_ht=1000.0, montant_tva=200.0)
        ],
        montant_tva_total=200.0,
        montant_ttc=1200.0,
    )
    bilan = _traiter(chemins, monkeypatch, facture)
    base = BaseFactures(chemins.base_db)

    assert bilan.a_verifier == []
    assert len(bilan.archives) == 1
    assert base.compter() == 1
    assert base.compter_a_valider() == 0


def test_anomalie_lisible_et_type_autre_en_attente(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    incoherente = _facture().model_copy(update={"montant_ttc": 999.0})
    bilan = _traiter(chemins, monkeypatch, incoherente, nom="incoherente.pdf")
    assert bilan.a_verifier == []
    assert bilan.a_valider == ["incoherente.pdf"]
    assert bilan.archives == []
    assert base.compter() == 0
    assert base.compter_a_valider() == 1
    en_attente = base.factures_a_valider()[0]
    assert any("Contrôle mathématique" in motif for motif in en_attente.motifs)
    assert (chemins.a_verifier / "incoherente_ANOMALIE.txt").is_file()

    autre = _facture(
        numero_facture="F-2026-200", type_document="autre"
    )
    bilan_autre = _traiter(chemins, monkeypatch, autre, nom="autre.pdf")
    assert bilan_autre.a_verifier == []
    assert bilan_autre.a_valider == ["autre.pdf"]
    assert bilan_autre.archives == []
    assert base.compter() == 0
    assert base.compter_a_valider() == 2
    par_numero = {f.numero_facture: f for f in base.factures_a_valider()}
    assert par_numero["F-2026-200"].type_document == "autre"
    assert any("Type de document" in motif for motif in par_numero["F-2026-200"].motifs)


def test_simulation_ne_cree_pas_de_facture_en_attente(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    bilan = _traiter(
        chemins, monkeypatch, _facture_chere(), simulation=pipeline.Simulation()
    )
    base = BaseFactures(chemins.base_db)
    assert bilan.a_verifier == ["facture.pdf"]
    assert bilan.a_valider == []
    assert bilan.en_dict()["a_verifier"] == 1
    assert bilan.en_dict()["a_valider"] == 0
    assert bilan.archives == []
    assert base.compter() == 0
    assert base.compter_a_valider() == 0
    assert (chemins.entree / "facture.pdf").is_file()
    assert not list(chemins.a_verifier.glob("*.pdf"))


def test_valider_facture_en_attente(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    _traiter(chemins, monkeypatch, _facture_chere())
    base = BaseFactures(chemins.base_db)
    en_attente = base.factures_a_valider()[0]

    ok, message = validation.valider(chemins, en_attente.id)
    assert ok is True
    assert "validée" in message
    assert base.compter() == 1
    assert base.compter_a_valider() == 0
    assert not (chemins.a_verifier / "facture.pdf").exists()
    assert not (chemins.a_verifier / "facture_ANOMALIE.txt").exists()
    facture = base.facture_par_entite("ACME SARL", "F-2026-500", "FACTURE")
    assert facture is not None
    assert facture.montant_ttc == 3000.0
    assert Path(facture.fichier_archive).is_file()
    assert Path(facture.fichier_archive).is_relative_to(chemins.archives.resolve())
    assert chemins.suivi_xlsx.is_file()
    assert chemins.tva_xlsx.is_file()
    assert (chemins.comptable / "ecritures_fec.txt").is_file()

    ok_encore, _ = validation.valider(chemins, en_attente.id)
    assert ok_encore is False
    assert base.compter() == 1


def test_anomalie_non_corrigee_ne_peut_pas_etre_validee(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    incoherente = _facture().model_copy(update={"montant_ttc": 999.0})
    _traiter(chemins, monkeypatch, incoherente)
    base = BaseFactures(chemins.base_db)
    en_attente = base.factures_a_valider()[0]

    ok, message = validation.valider(chemins, en_attente.id)
    assert ok is False
    assert "Corriger" in message
    assert base.compter() == 0
    assert base.compter_a_valider() == 1
    assert (chemins.a_verifier / "facture.pdf").is_file()


def test_corriger_et_valider_facture_en_attente(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    incoherente = _facture().model_copy(update={"montant_ttc": 999.0})
    _traiter(chemins, monkeypatch, incoherente)
    base = BaseFactures(chemins.base_db)
    en_attente = base.factures_a_valider()[0]

    ok, message = validation.corriger_et_valider(
        chemins,
        en_attente.id,
        "ACME SARL",
        "F-2026-100",
        "2026-01-15",
        "120,00",
        "FACTURE",
        "",
    )
    assert ok is True
    assert "validée" in message
    assert base.compter() == 1
    assert base.compter_a_valider() == 0
    facture = base.facture_par_entite("ACME SARL", "F-2026-100", "FACTURE")
    assert facture is not None
    assert facture.montant_ht == 100.0
    assert facture.montant_tva_total == 20.0
    assert facture.montant_ttc == 120.0
    assert Path(facture.fichier_archive).is_file()


def test_corriger_taux_tva_puis_valider(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    taux_inconnu = _facture(
        numero_facture="F-TVA-85",
        montant_ht=100.0,
        ventilation_tva=[LigneTVA(taux=8.5, base_ht=100.0, montant_tva=8.5)],
        montant_tva_total=8.5,
        montant_ttc=108.5,
    )
    _traiter(chemins, monkeypatch, taux_inconnu)
    base = BaseFactures(chemins.base_db)
    en_attente = base.factures_a_valider()[0]

    ok, message = validation.corriger_et_valider(
        chemins,
        en_attente.id,
        "ACME SARL",
        "F-TVA-85",
        "2026-01-15",
        "108,50",
        "FACTURE",
        "20",
    )
    assert ok is True
    assert "20 %" in message
    facture = base.facture_par_entite("ACME SARL", "F-TVA-85", "FACTURE")
    assert facture is not None
    assert facture.montant_ttc == 108.5
    assert tva.taux_sans_compte(facture.ventilation) == []
    assert facture.ventilation[0]["taux"] == 20.0


def test_refuser_facture_en_attente(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    incoherente = _facture().model_copy(update={"montant_ttc": 999.0})
    _traiter(chemins, monkeypatch, incoherente)
    base = BaseFactures(chemins.base_db)
    en_attente = base.factures_a_valider()[0]

    ok, message = validation.refuser(chemins, en_attente.id)
    assert ok is True
    assert "refusée" in message
    assert base.compter() == 0
    assert base.compter_a_valider() == 0
    assert (chemins.ecartes / "facture.pdf").is_file()
    assert not (chemins.a_verifier / "facture.pdf").exists()
    assert not (chemins.a_verifier / "facture_ANOMALIE.txt").exists()

    ok_encore, _ = validation.refuser(chemins, en_attente.id)
    assert ok_encore is False


def test_doublon_en_attente_bloque_enregistrement(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    incoherente = _facture().model_copy(update={"montant_ttc": 999.0})
    _traiter(chemins, monkeypatch, incoherente)
    base = BaseFactures(chemins.base_db)

    with pytest.raises(DoublonDetecte):
        base.enregistrer(_facture(), "b" * 64, "test", "autre.pdf")


def test_deux_factures_sans_numero_restent_en_attente(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    facture = _facture(numero_facture="")
    bilan_un = _traiter(chemins, monkeypatch, facture, nom="sans-numero-1.pdf")
    bilan_deux = _traiter(chemins, monkeypatch, facture, nom="sans-numero-2.pdf")

    assert bilan_un.a_verifier == []
    assert bilan_un.a_valider == ["sans-numero-1.pdf"]
    assert bilan_deux.a_verifier == []
    assert bilan_deux.a_valider == ["sans-numero-2.pdf"]
    assert bilan_deux.doublons == []
    assert base.compter_a_valider() == 2
    assert (chemins.a_verifier / "sans-numero-2.pdf").is_file()


def test_entites_sas_sarl_en_attente_distinctes(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    sas = _facture_chere().model_copy(
        update={"fournisseur_brut": "ACME SAS", "numero_facture": "F-ENT-1"}
    )
    sarl = _facture_chere().model_copy(
        update={"fournisseur_brut": "ACME SARL", "numero_facture": "F-ENT-1"}
    )
    bilan_sas = _traiter(chemins, monkeypatch, sas, nom="sas.pdf")
    bilan_sarl = _traiter(chemins, monkeypatch, sarl, nom="sarl.pdf")

    assert bilan_sas.a_verifier == []
    assert bilan_sas.a_valider == ["sas.pdf"]
    assert bilan_sarl.a_verifier == []
    assert bilan_sarl.a_valider == ["sarl.pdf"]
    assert bilan_sarl.doublons == []
    assert base.compter_a_valider() == 2


def test_ancienne_facture_ambigue_validee_comme_entite_distincte(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    ancienne = _facture(fournisseur_brut="ACME", numero_facture="F-AMB-1")
    id_ancienne = base.enregistrer(ancienne, "1" * 64, "test", "ancienne.pdf")
    nouvelle = _facture(fournisseur_brut="ACME SARL", numero_facture="F-AMB-1")
    bilan = _traiter(chemins, monkeypatch, nouvelle, nom="ambigu.pdf")

    assert bilan.a_verifier == []
    assert bilan.a_valider == ["ambigu.pdf"]
    assert base.compter_a_valider() == 1
    en_attente = base.factures_a_valider()[0]
    assert "entité distincte" in en_attente.motifs[0]

    ok, message = validation.valider(chemins, en_attente.id)
    assert ok is True, message
    assert base.compter() == 2
    assert base.compter_a_valider() == 0
    stockee = base.facture_par_cle("ACME SARL", "F-AMB-1", "FACTURE")
    assert stockee is not None
    assert stockee.id != id_ancienne


def test_type_autre_refuse_la_validation_simple(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    autre = _facture(numero_facture="F-2026-300", type_document="autre")
    _traiter(chemins, monkeypatch, autre, nom="autre.pdf")
    en_attente = base.factures_a_valider()[0]

    ok, message = validation.valider(chemins, en_attente.id)
    assert ok is False
    assert "ni une facture ni un avoir" in message
    assert base.compter() == 0
    assert base.compter_a_valider() == 1

    ok, message = validation.corriger_et_valider(
        chemins,
        en_attente.id,
        "ACME SARL",
        "F-2026-300",
        "2026-01-15",
        "120,00",
        "FACTURE",
        "",
    )
    assert ok is True, message
    assert base.compter() == 1
    assert base.compter_a_valider() == 0


def test_pdf_modifie_ou_absent_bloque_la_validation(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    _traiter(chemins, monkeypatch, _facture_chere())
    base = BaseFactures(chemins.base_db)
    en_attente = base.factures_a_valider()[0]
    pdf = chemins.a_verifier / "facture.pdf"

    pdf.write_bytes(b"%PDF modifie")
    ok, message = validation.valider(chemins, en_attente.id)
    assert ok is False
    assert "modifié" in message
    assert base.compter() == 0
    assert base.compter_a_valider() == 1
    assert pdf.is_file()

    pdf.unlink()
    ok, message = validation.valider(chemins, en_attente.id)
    assert ok is False
    assert "introuvable" in message
    assert base.compter() == 0
    assert base.compter_a_valider() == 1

    ok, message = validation.refuser(chemins, en_attente.id)
    assert ok is True
    assert base.compter_a_valider() == 0


def test_echec_insertion_en_attente_est_signale(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    def echouer(*_args: object, **_kwargs: object) -> int:
        raise RuntimeError("base indisponible")

    monkeypatch.setattr(BaseFactures, "enregistrer_a_valider", echouer)
    bilan = _traiter(chemins, monkeypatch, _facture_chere())
    base = BaseFactures(chemins.base_db)

    assert base.compter_a_valider() == 0
    assert (chemins.a_verifier / "facture.pdf").is_file()
    assert any(
        "fiche de validation non créée" in evenement.message
        for evenement in bilan.evenements
    )
    assert bilan.a_valider == []
    assert bilan.a_verifier == ["facture.pdf"]
    assert bilan.en_dict()["a_valider"] == 0
    assert bilan.en_dict()["a_verifier"] == 1
    assert not any(evenement.a_valider for evenement in bilan.evenements)


def test_pdf_illisible_reste_a_verifier_sans_attente(chemins: Chemins) -> None:
    pdf = chemins.entree / "illisible.pdf"
    pdf.write_bytes(b"pas un pdf")
    bilan = pipeline.Bilan()
    pipeline.traiter_pdf(
        pdf, BaseFactures(chemins.base_db), bilan, chemins, utiliser_ia=False
    )
    assert bilan.a_verifier == ["illisible.pdf"]
    assert bilan.a_valider == []
    assert bilan.en_dict()["a_verifier"] == 1
    assert bilan.en_dict()["a_valider"] == 0


def test_sauvegarde_et_restauration_d_un_pdf_en_attente(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    _traiter(chemins, monkeypatch, _facture_chere(), nom="attente.pdf")
    dossier, copies = sauvegarde.creer(chemins, chemins.sauvegardes)
    assert dossier is not None
    assert copies > 0
    assert (dossier / "A_VERIFIER" / "attente.pdf.enc").is_file()
    valide, raison = sauvegarde.verifier_manifeste(dossier)
    assert valide, raison

    cible = chemins.entree.parent / "restauration"
    resultat = sauvegarde.restaurer(dossier, cible)
    assert resultat["verifie"] is True
    restaure = cible / "A_VERIFIER" / "attente.pdf"
    assert restaure.read_bytes() == (chemins.a_verifier / "attente.pdf").read_bytes()
    base_restauree = BaseFactures(cible / "data" / "factures.db")
    lignes = base_restauree.factures_a_valider()
    assert len(lignes) == 1
    chemins_restaures = replace(
        chemins, base_db=cible / "data" / "factures.db", a_verifier=cible / "A_VERIFIER"
    )
    assert validation.chemin_pdf(chemins_restaures, lignes[0]) == restaure.resolve()


def test_avoir_numero_origine_corrige(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    base.enregistrer(_facture(), "1" * 64, "test", "origine.pdf")
    avoir = _facture(
        type_document="avoir",
        numero_facture="AV-2026-200",
        numero_facture_origine="F-INTROUVABLE",
        montant_ht=50.0,
        ventilation_tva=[LigneTVA(taux=20.0, base_ht=50.0, montant_tva=10.0)],
        montant_tva_total=10.0,
        montant_ttc=60.0,
        est_un_avoir=True,
    )
    pdf = chemins.a_verifier / "avoir.pdf"
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    with pdf.open("wb") as flux:
        redacteur.write(flux)
    identifiant = base.enregistrer_a_valider(
        avoir,
        empreinte=sha256_fichier(pdf),
        source="test",
        fichier_source="avoir.pdf",
        motifs=["Avoir à vérifier"],
        fichier_archive=str(pdf),
    )

    ok, message = validation.corriger_et_valider(
        chemins,
        identifiant,
        "ACME SARL",
        "AV-2026-200",
        "2026-01-15",
        "60,00",
        "AVOIR",
        "",
        "F-2026-100",
    )
    assert ok is True, message
    avoir_en_base = base.facture_par_entite("ACME SARL", "AV-2026-200", "AVOIR")
    assert avoir_en_base is not None
    assert avoir_en_base.facture_origine_id is not None
    assert base.compter_a_valider() == 0


def test_avoir_en_attente_corrige_puis_valide(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> None:
    base = BaseFactures(chemins.base_db)
    base.enregistrer(_facture(), "1" * 64, "test", "origine.pdf")
    avoir = _facture(
        type_document="avoir",
        numero_facture="AV-2026-100",
        numero_facture_origine="F-2026-100",
        montant_ht=50.0,
        ventilation_tva=[LigneTVA(taux=8.5, base_ht=50.0, montant_tva=4.25)],
        montant_tva_total=4.25,
        montant_ttc=54.25,
        est_un_avoir=True,
    )
    _traiter(chemins, monkeypatch, avoir, nom="avoir.pdf")
    assert base.compter_a_valider() == 1
    en_attente = base.factures_a_valider()[0]
    assert en_attente.est_avoir is True

    ok, message = validation.corriger_et_valider(
        chemins,
        en_attente.id,
        "ACME SARL",
        "AV-2026-100",
        "2026-01-15",
        "54,25",
        "AVOIR",
        "20",
    )
    assert ok is True, message
    avoir_en_base = base.facture_par_entite("ACME SARL", "AV-2026-100", "AVOIR")
    assert avoir_en_base is not None
    assert avoir_en_base.facture_origine_id is not None
    assert base.compter() == 2
    assert base.compter_a_valider() == 0
