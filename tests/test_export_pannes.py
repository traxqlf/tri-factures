"""Tests de panne sur l'export comptable (disque, Excel, PDF, coupure)."""

from __future__ import annotations

import errno
import logging
import os
import threading
from pathlib import Path
from types import SimpleNamespace

import pytest
from pypdf import PdfWriter

from src import (
    api_gui,
    ecriture_atomique,
    excel_manager,
    export_comptable,
    pipeline,
    verification_pdf,
)
from src.config import Chemins
from src.database import BaseFactures
from src.extractor import FactureExtraite


def _pdf_valide(chemin: Path) -> Path:
    chemin.parent.mkdir(parents=True, exist_ok=True)
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    with chemin.open("wb") as flux:
        redacteur.write(flux)
    return chemin


def _contenu_dossier(racine: Path) -> dict[str, bytes]:
    return {
        chemin.relative_to(racine).as_posix(): chemin.read_bytes()
        for chemin in sorted(racine.rglob("*"))
        if chemin.is_file()
    }


def _preparer_ancien_dossier(
    base: BaseFactures, chemins: Chemins, facture: FactureExtraite
) -> Path:
    pdf = _pdf_valide(chemins.archives / "ACME" / "facture.pdf")
    identifiant = base.enregistrer(
        facture, verification_pdf.sha256(pdf), "test", "facture.pdf"
    )
    base.definir_archive(identifiant, "archives/ACME/facture.pdf")
    excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    resultat = export_comptable.preparer(base, chemins, strict=True)
    assert resultat["ok"] is True
    assert (chemins.comptable / "ecritures_fec.txt").is_file()
    return pdf


def _sans_residu(chemins: Chemins) -> bool:
    parent = chemins.comptable.parent
    nom = chemins.comptable.name
    return not any(parent.glob(f".{nom}-*")) and not any(
        parent.glob(f".{nom}.ancien-*")
    )


def _alertes(resultat: dict[str, object]) -> list[str]:
    avertissements = resultat.get("avertissements", [])
    if not isinstance(avertissements, (list, tuple)):
        return []
    return [str(alerte) for alerte in avertissements]


def _api_pour_tri(
    chemins: Chemins, monkeypatch: pytest.MonkeyPatch
) -> tuple[api_gui.Api, list[tuple[str, dict[str, object]]]]:
    pousses: list[tuple[str, dict[str, object]]] = []
    api = api_gui.Api.__new__(api_gui.Api)
    api.reglages = SimpleNamespace(
        boite_active=lambda _nom: False,
        chemins=lambda: chemins,
        get=lambda _cle, defaut=None: defaut,
        cle_pour=lambda: None,
        recherche_depuis=lambda: "",
    )
    api._fenetre = None
    api._en_cours = False
    api._verrou = threading.Lock()
    api._arret = None
    monkeypatch.setattr(
        api, "_pousser", lambda fonction, charge: pousses.append((fonction, charge))
    )
    monkeypatch.setattr(api, "exporter_numbers", lambda: {"ok": True})
    return api, pousses


def _disque_plein(*_args: object, **_kwargs: object) -> None:
    raise OSError(errno.ENOSPC, "No space left on device")


def _verrouiller_copie_excel(monkeypatch: pytest.MonkeyPatch) -> None:
    vrai_copier = ecriture_atomique.copier_fichier

    def copie_verrouillee(source: Path, destination: Path) -> Path:
        if Path(destination).name == "suivi_factures.xlsx":
            raise PermissionError(errno.EACCES, "Permission denied", str(source))
        return vrai_copier(source, destination)

    monkeypatch.setattr(ecriture_atomique, "copier_fichier", copie_verrouillee)


def _couper_remplacement(chemins: Chemins, monkeypatch: pytest.MonkeyPatch) -> None:
    vrai_replace = os.replace
    prefixe_staging = f".{chemins.comptable.name}-"

    def replace_coupe(source: Path, destination: Path) -> None:
        if Path(destination) == chemins.comptable and Path(source).name.startswith(
            prefixe_staging
        ):
            raise KeyboardInterrupt
        vrai_replace(source, destination)

    monkeypatch.setattr(export_comptable.os, "replace", replace_coupe)


def test_panne_disque_plein_garde_ancien_dossier_et_alerte(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _preparer_ancien_dossier(base, chemins, facture)
    ancien = _contenu_dossier(chemins.comptable)

    monkeypatch.setattr(export_comptable, "ecrire_fec", _disque_plein)
    resultat = export_comptable.preparer(base, chemins)

    assert resultat["ok"] is False
    alertes = _alertes(resultat)
    assert any("disque est plein" in alerte.lower() for alerte in alertes)
    assert any("ancien dossier est conservé" in alerte for alerte in alertes)
    assert _contenu_dossier(chemins.comptable) == ancien
    assert _sans_residu(chemins)
    with pytest.raises(OSError, match="No space left on device"):
        export_comptable.preparer(base, chemins, strict=True)
    assert _contenu_dossier(chemins.comptable) == ancien


def test_panne_excel_ouvert_garde_ancien_dossier_et_alerte(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _preparer_ancien_dossier(base, chemins, facture)
    ancien = _contenu_dossier(chemins.comptable)
    _verrouiller_copie_excel(monkeypatch)
    resultat = export_comptable.preparer(base, chemins)

    assert resultat["ok"] is False
    alertes = _alertes(resultat)
    assert any("classeur" in alerte and "Excel" in alerte for alerte in alertes)
    assert any("ancien dossier est conservé" in alerte for alerte in alertes)
    assert _contenu_dossier(chemins.comptable) == ancien
    assert _sans_residu(chemins)


def test_panne_pdf_manquant_garde_ancien_dossier_et_alerte(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
) -> None:
    pdf = _preparer_ancien_dossier(base, chemins, facture)
    ancien = _contenu_dossier(chemins.comptable)
    pdf.unlink()

    resultat = export_comptable.preparer(base, chemins)

    assert resultat["ok"] is False
    alertes = _alertes(resultat)
    assert any(
        "PDF" in alerte and ("introuvable" in alerte or "manquant" in alerte)
        for alerte in alertes
    )
    assert any("ancien dossier est conservé" in alerte for alerte in alertes)
    assert _contenu_dossier(chemins.comptable) == ancien
    assert (chemins.comptable / "factures" / "2026-01" / "facture.pdf").is_file()
    assert _sans_residu(chemins)


def test_panne_coupure_pendant_export_garde_ancien_dossier(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
    caplog: pytest.LogCaptureFixture,
) -> None:
    _preparer_ancien_dossier(base, chemins, facture)
    ancien = _contenu_dossier(chemins.comptable)
    _couper_remplacement(chemins, monkeypatch)
    with caplog.at_level(logging.WARNING):
        with pytest.raises(KeyboardInterrupt):
            export_comptable.preparer(base, chemins)

    assert _contenu_dossier(chemins.comptable) == ancien
    assert _sans_residu(chemins)
    assert any(
        "Exportation interrompue" in message
        and "ancien dossier du comptable est conservé" in message
        for message in caplog.messages
    )


@pytest.mark.parametrize(
    ("panne", "attendus"),
    [
        ("disque_plein", ("disque est plein", "ancien dossier est conservé")),
        ("excel_ouvert", ("Excel", "ancien dossier est conservé")),
        ("pdf_manquant", ("PDF", "introuvable", "ancien dossier est conservé")),
        (
            "coupure",
            (
                "exportation",
                "interrompue",
                "ancien dossier du comptable est conservé",
            ),
        ),
    ],
)
def test_panne_export_reelle_alerte_transmise_a_l_interface(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
    panne: str,
    attendus: tuple[str, ...],
) -> None:
    """Chaque panne réelle arrive jusqu'au message poussé à la page."""
    pdf = _preparer_ancien_dossier(base, chemins, facture)
    ancien = _contenu_dossier(chemins.comptable)

    if panne == "disque_plein":
        monkeypatch.setattr(export_comptable, "ecrire_fec", _disque_plein)
    elif panne == "excel_ouvert":
        _verrouiller_copie_excel(monkeypatch)
    elif panne == "pdf_manquant":
        pdf.unlink()
    else:
        _couper_remplacement(chemins, monkeypatch)

    api, pousses = _api_pour_tri(chemins, monkeypatch)
    api._executer_tri(False)

    fonction, charge = pousses[-1]
    if panne == "coupure":
        assert fonction == "triErreur"
        assert charge.get("interruption") is True
        alertes = [str(charge.get("message", ""))]
    else:
        assert fonction == "triTermine"
        alertes = [str(alerte) for alerte in charge.get("avertissements", [])]
    texte = " ".join(alertes).lower()
    for attendu in attendus:
        assert attendu.lower() in texte
    assert _contenu_dossier(chemins.comptable) == ancien
    assert _sans_residu(chemins)
    assert api._en_cours is False


def test_coupure_pendant_le_tri_sans_interface_remonte_l_interruption(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """En ligne de commande, Ctrl+C garde son effet d'arrêt immédiat."""
    _preparer_ancien_dossier(base, chemins, facture)
    ancien = _contenu_dossier(chemins.comptable)
    _couper_remplacement(chemins, monkeypatch)
    with pytest.raises(KeyboardInterrupt):
        pipeline.executer(
            avec_gmail=False, avec_outlook=False, avec_ia=False, chemins=chemins
        )

    assert _contenu_dossier(chemins.comptable) == ancien
    assert _sans_residu(chemins)


def test_coupure_sans_dossier_restaure_message_verifier(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Si la restauration échoue, le message ne prétend pas le contraire."""
    _preparer_ancien_dossier(base, chemins, facture)
    ancien = _contenu_dossier(chemins.comptable)
    cible = chemins.comptable
    vrai_replace = os.replace

    def sequence(source: Path, destination: Path) -> None:
        source_path = Path(source)
        destination_path = Path(destination)
        if destination_path == cible and source_path.name.startswith(
            f".{cible.name}-"
        ):
            raise KeyboardInterrupt
        if destination_path == cible and source_path.name.startswith(
            f".{cible.name}.ancien-"
        ):
            raise PermissionError(errno.EACCES, "Permission denied", str(source))
        vrai_replace(source, destination)

    monkeypatch.setattr(export_comptable.os, "replace", sequence)
    with pytest.raises(KeyboardInterrupt) as erreur:
        export_comptable.preparer(base, chemins)

    assert "n'est pas à sa place" in str(erreur.value)
    restes = list(cible.parent.glob(f".{cible.name}.ancien-*"))
    assert restes
    assert _contenu_dossier(restes[0]) == ancien
    assert not cible.exists()


def test_panne_coupure_restaure_ancien_dossier_et_alerte(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
) -> None:
    _preparer_ancien_dossier(base, chemins, facture)
    ancien = _contenu_dossier(chemins.comptable)
    dossier_ancien = chemins.comptable.with_name(
        f".{chemins.comptable.name}.ancien-coupure"
    )
    os.replace(chemins.comptable, dossier_ancien)
    chemins.tva_xlsx.unlink()

    resultat = export_comptable.preparer(base, chemins)

    assert resultat["ok"] is False
    alertes = _alertes(resultat)
    assert any(
        "interrompue" in alerte and "remis en place" in alerte for alerte in alertes
    )
    assert any("ancien dossier est conservé" in alerte for alerte in alertes)
    assert _contenu_dossier(chemins.comptable) == ancien
    assert not dossier_ancien.exists()
    assert _sans_residu(chemins)


def test_panne_excel_ouvert_pendant_le_tri_garde_ancien_dossier(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _preparer_ancien_dossier(base, chemins, facture)
    ancien = _contenu_dossier(chemins.comptable)
    base.enregistrer(
        facture.model_copy(update={"numero_facture": "F-2026-002"}),
        "e" * 64,
        "test",
        "facture2.pdf",
    )

    def verrouille(*_args: object, **_kwargs: object) -> None:
        raise PermissionError(
            errno.EACCES, "Permission denied", str(chemins.suivi_xlsx)
        )

    monkeypatch.setattr(excel_manager, "synchroniser", verrouille)
    bilan = pipeline.executer(
        avec_gmail=False, avec_outlook=False, avec_ia=False, chemins=chemins
    )

    alertes = [str(alerte) for alerte in bilan.avertissements]
    assert any(
        "Excel" in alerte and "pas pu être mis à jour" in alerte
        for alerte in alertes
    )
    assert any("ancien dossier est conservé" in alerte for alerte in alertes)
    assert _contenu_dossier(chemins.comptable) == ancien
    assert _sans_residu(chemins)


def test_panne_coupure_avant_remplacement_signalee_au_passage_suivant(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
) -> None:
    _preparer_ancien_dossier(base, chemins, facture)
    reste = chemins.comptable.parent / f".{chemins.comptable.name}-interrompu"
    reste.mkdir()
    (reste / "brouillon.txt").write_text("interrompu", encoding="utf-8")

    resultat = export_comptable.preparer(base, chemins)

    assert resultat["ok"] is True
    alertes = _alertes(resultat)
    assert any(
        "exportation précédente a été interrompue" in alerte.lower()
        for alerte in alertes
    )
    assert any(
        "fichiers temporaires" in alerte and "nettoyés" in alerte
        for alerte in alertes
    )
    assert not reste.exists()
    assert _sans_residu(chemins)
    assert (chemins.comptable / "ecritures_fec.txt").is_file()


def test_panne_coupure_restauration_impossible_signalee(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _preparer_ancien_dossier(base, chemins, facture)
    ancien = _contenu_dossier(chemins.comptable)
    dossier_ancien = chemins.comptable.with_name(
        f".{chemins.comptable.name}.ancien-coupure"
    )
    os.replace(chemins.comptable, dossier_ancien)
    chemins.tva_xlsx.unlink()
    vrai_replace = os.replace

    def refuse_restauration(source: Path, destination: Path) -> None:
        if Path(source) == dossier_ancien:
            raise PermissionError(errno.EACCES, "Permission denied", str(source))
        vrai_replace(source, destination)

    monkeypatch.setattr(export_comptable.os, "replace", refuse_restauration)
    resultat = export_comptable.preparer(base, chemins)

    assert resultat["ok"] is False
    alertes = _alertes(resultat)
    assert any("n'a pas pu être remis en place" in alerte for alerte in alertes)
    assert dossier_ancien.exists()
    assert _contenu_dossier(dossier_ancien) == ancien
    assert not chemins.comptable.exists()
