"""Revue visuelle reproductible des écrans principaux.

Exécution :
    ./.venv/bin/python -m pytest tests_visuels -q
"""

from __future__ import annotations

import json
from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook
from outils import (
    SAUVEGARDE_FICTIVE,
    capture,
    dessiner_tableaux,
    etat_interface,
    ouvrir_interface,
    refus_manifeste_absent,
    scanner_accessibilite,
)

from src import import_excel
from src.database import BaseFactures


def _assert_accessibilite(page, nom: str) -> None:
    # Évite qu'un en-tête collant recouvre un contrôle au moment du scan.
    page.evaluate("window.scrollTo(0, 0)")
    donnees = scanner_accessibilite(page, nom)
    violations = donnees.get("violations", [])
    incomplets = [
        controle
        for controle in donnees.get("incomplete", [])
        if controle.get("impact") in {"serious", "critical"}
    ]
    assert not violations, json.dumps(violations, ensure_ascii=False, indent=2)
    assert not incomplets, json.dumps(incomplets, ensure_ascii=False, indent=2)


def test_tableau_de_bord_vide(navigateur) -> None:
    etat = etat_interface()
    page = ouvrir_interface(navigateur, etat)
    try:
        assert page.locator("#resultat-factures").inner_text() == "0"
        assert page.locator("#bloc-totaux").is_hidden()
        assert page.locator("#bloc-echeances").is_hidden()
        assert page.locator("#bloc-factures").is_hidden()
        assert page.locator("#bloc-mois").is_hidden()
        assert "0 facture déposée" in page.locator("#compteur").inner_text()
        capture(page, "01-tableau-de-bord-vide.png")
    finally:
        page.close()


def test_tableau_de_bord_avec_factures(navigateur) -> None:
    tableaux, bilan = dessiner_tableaux()
    etat = etat_interface(tableaux=tableaux, bilan=bilan, fichiers=3)
    page = ouvrir_interface(navigateur, etat)
    try:
        assert page.locator("#resultat-factures").inner_text() == "3"
        assert page.locator("#bloc-totaux").is_visible()
        assert page.locator("#bloc-factures").is_visible()
        assert page.locator("#bloc-mois").is_visible()
        assert page.locator(".nom-fournisseur").first.inner_text() == "MOTOSERVICE ALES"
        assert page.locator("#total-ttc").inner_text() == "1 496,71 €"
        assert page.locator("#corps-mois tr").count() == 2
        capture(page, "02-tableau-de-bord-factures.png")
    finally:
        page.close()


def test_tableau_de_bord_factures_echues_et_action(navigateur) -> None:
    tableaux, bilan = dessiner_tableaux()
    etat = etat_interface(tableaux=tableaux, bilan=bilan, fichiers=3)
    etat["paiements"] = {
        "total": 2,
        "montant_total": 1626.7,
        "factures": [
            {
                "id": 3,
                "fournisseur": "MOTOSERVICE ALES",
                "numero": "FA-2026-118",
                "date": "2026-12-03",
                "date_echeance": "2026-11-30",
                "jours_retard": 16,
                "montant": 1240.5,
                "a_pdf": True,
            },
            {
                "id": 2,
                "fournisseur": "ASSURANCE MOTO",
                "numero": "A-7781",
                "date": "2026-11-28",
                "date_echeance": "2026-11-15",
                "jours_retard": 31,
                "montant": 386.2,
                "a_pdf": False,
            },
        ],
    }
    page = ouvrir_interface(navigateur, etat)
    try:
        bloc = page.locator("#bloc-echeances")
        assert bloc.is_visible()
        detail = page.locator("#detail-echeances").inner_text()
        assert "2 factures échues non payées" in detail
        assert "1 626,70 €" in detail
        lignes = page.locator("#liste-echeances .ligne-echeance")
        assert lignes.count() == 2
        premiere = lignes.first.inner_text()
        assert "MOTOSERVICE ALES" in premiere
        assert "n° FA-2026-118" in premiere
        assert "1 240,50 €" in premiere
        assert "échéance le 30/11/2026" in premiere
        assert "retard de 16 jours" in premiere
        assert lignes.first.locator("button").all_inner_texts() == [
            "Marquer payée",
            "Ouvrir le PDF",
        ]
        assert lignes.nth(1).locator("button").all_inner_texts() == [
            "Marquer payée",
            "PDF introuvable",
        ]
        assert lignes.nth(1).locator("button").nth(1).is_disabled()
        _assert_accessibilite(page, "tableau-echeances")
        capture(page, "29-tableau-echeances.png")

        page.evaluate(
            """() => {
              window.__reponsesApi.modifier_paiement_facture = async () => {
                const etatSuivant = JSON.parse(JSON.stringify(window.__etatMock));
                etatSuivant.paiements = { total: 0, montant_total: 0, factures: [] };
                return {
                  ok: true,
                  message: "Facture marquée payée.",
                  etat: etatSuivant,
                };
              };
            }"""
        )
        lignes.first.locator("button", has_text="Marquer payée").click()
        page.wait_for_selector("#message:not([hidden])")
        page.wait_for_selector("#bloc-echeances", state="hidden")
        appels = page.evaluate(
            "window.__appels.filter((appel) => appel.nom === 'modifier_paiement_facture')"
        )
        assert len(appels) == 1
        assert appels[0]["args"] == [3, "2026-11-30", date.today().isoformat()]
        assert "Facture marquée payée" in page.locator("#message").inner_text()
    finally:
        page.close()


def test_mes_factures_suivi_paiement_et_correction(navigateur) -> None:
    tableaux, bilan = dessiner_tableaux()
    etat = etat_interface(tableaux=tableaux, bilan=bilan, fichiers=4)
    recherche = {
        "total": 4,
        "tronque": False,
        "resultats": [
            {
                "id": 4,
                "date": "2026-01-15",
                "fournisseur": "ACME SARL",
                "numero": "F-2026-004",
                "montant": 120.0,
                "avoir": False,
                "a_pdf": True,
                "date_echeance": "2026-01-31",
                "date_paiement": "",
                "payee": False,
                "en_retard": True,
                "jours_retard": 42,
                "statut": "en_retard",
            },
            {
                "id": 3,
                "date": "2026-01-20",
                "fournisseur": "BIHR SAS",
                "numero": "F-2026-003",
                "montant": 90.0,
                "avoir": False,
                "a_pdf": True,
                "date_echeance": "2026-02-01",
                "date_paiement": "2026-01-25",
                "payee": True,
                "en_retard": False,
                "jours_retard": 0,
                "statut": "payee",
            },
            {
                "id": 2,
                "date": "2026-01-10",
                "fournisseur": "MOTOSERVICE ALES",
                "numero": "F-2026-002",
                "montant": 386.2,
                "avoir": False,
                "a_pdf": False,
                "date_echeance": "2027-01-10",
                "date_paiement": "",
                "payee": False,
                "en_retard": False,
                "jours_retard": 0,
                "statut": "a_payer",
            },
            {
                "id": 1,
                "date": "2026-01-05",
                "fournisseur": "ADIDAS FRANCE",
                "numero": "ADI-9021",
                "montant": -129.99,
                "avoir": True,
                "a_pdf": True,
                "date_echeance": "",
                "date_paiement": "",
                "payee": False,
                "en_retard": False,
                "jours_retard": 0,
                "statut": "avoir",
            },
        ],
    }
    page = ouvrir_interface(navigateur, etat, recherche=recherche)
    try:
        page.click("#bouton-factures")
        page.wait_for_selector("#voile-factures:not([hidden])")
        lignes = page.locator("#liste-recherche-factures .ligne-recherche")
        assert lignes.count() == 4
        assert page.locator("#liste-recherche-factures .etiquette-paiement").all_inner_texts() == [
            "En retard",
            "Payée",
            "À payer",
        ]
        assert page.locator(".detail-paiement-facture").all_inner_texts() == [
            "Échéance le 31/01/2026 — en retard de 42 jours",
            "Payée le 25/01/2026 — échéance du 01/02/2026",
            "Échéance le 10/01/2027",
        ]
        assert lignes.nth(0).locator("button").all_inner_texts() == [
            "Marquer payée",
            "Ouvrir le PDF",
            "Corriger",
            "Annuler",
        ]
        assert lignes.nth(1).locator("button").all_inner_texts() == [
            "Marquer à payer",
            "Ouvrir le PDF",
            "Corriger",
            "Annuler",
        ]
        assert lignes.nth(2).locator("button", has_text="PDF introuvable").is_disabled()
        assert lignes.nth(3).locator(".etiquette-paiement").count() == 0
        assert lignes.nth(3).locator("button").all_inner_texts() == [
            "Ouvrir le PDF",
            "Corriger",
            "Annuler",
        ]
        _assert_accessibilite(page, "mes-factures-paiements")
        capture(page, "30-mes-factures-paiements.png", plein_ecran=False)

        # Action rapide depuis « Mes factures » : le bouton envoie la date du jour.
        lignes.nth(0).locator("button", has_text="Marquer payée").click()
        page.wait_for_function(
            "() => window.__appels.some((appel) => appel.nom === 'modifier_paiement_facture')"
        )
        appels_paiement = page.evaluate(
            "window.__appels.filter((appel) => appel.nom === 'modifier_paiement_facture')"
        )
        assert appels_paiement[-1]["args"] == [
            4,
            "2026-01-31",
            date.today().isoformat(),
        ]
        page.wait_for_function(
            "() => window.__appels.filter((appel) => appel.nom === "
            "'rechercher_dans_mes_factures').length >= 2"
        )
        lignes = page.locator("#liste-recherche-factures .ligne-recherche")
        assert lignes.count() == 4

        # Corriger une facture à payer : « Payée » préremplit la date du jour,
        # et une date vide est refusée avant tout appel.
        lignes.nth(0).locator("button", has_text="Corriger").click()
        page.wait_for_selector("#voile-corriger:not([hidden])")
        assert page.locator("#corriger-statut-paiement").input_value() == "a_payer"
        assert page.locator("#bloc-date-paiement").is_hidden()
        page.select_option("#corriger-statut-paiement", "payee")
        assert page.locator("#bloc-date-paiement").is_visible()
        assert page.locator("#corriger-date-paiement").input_value() == date.today().isoformat()
        page.fill("#corriger-date-paiement", "")
        page.click("#bouton-enregistrer-correction")
        assert "Indiquez la date de paiement" in page.locator("#note-correction").inner_text()
        assert page.locator("#voile-corriger").is_visible()
        assert not page.evaluate(
            "window.__appels.some((appel) => appel.nom === 'corriger_facture')"
        )
        page.click("#bouton-abandonner-correction")
        page.wait_for_selector("#voile-factures:not([hidden])")
        page.wait_for_function(
            "() => document.querySelectorAll('#liste-recherche-factures .ligne-recherche').length === 4"
        )
        lignes = page.locator("#liste-recherche-factures .ligne-recherche")

        lignes.nth(1).locator("button", has_text="Corriger").click()
        page.wait_for_selector("#voile-corriger:not([hidden])")
        assert page.locator("#bloc-paiement").is_visible()
        assert page.locator("#corriger-echeance").input_value() == "2026-02-01"
        assert page.locator("#corriger-statut-paiement").input_value() == "payee"
        assert page.locator("#bloc-date-paiement").is_visible()
        assert page.locator("#corriger-date-paiement").input_value() == "2026-01-25"

        page.select_option("#corriger-type", "AVOIR")
        assert page.locator("#bloc-paiement").is_hidden()
        page.select_option("#corriger-type", "FACTURE")
        assert page.locator("#bloc-paiement").is_visible()
        assert page.locator("#corriger-date-paiement").input_value() == "2026-01-25"

        page.select_option("#corriger-statut-paiement", "a_payer")
        assert page.locator("#bloc-date-paiement").is_hidden()
        page.select_option("#corriger-statut-paiement", "payee")
        assert page.locator("#bloc-date-paiement").is_visible()
        assert page.locator("#corriger-date-paiement").input_value() == "2026-01-25"

        page.fill("#corriger-echeance", "2026-02-15")
        _assert_accessibilite(page, "corriger-paiement")
        capture(page, "31-corriger-paiement.png", plein_ecran=False)
        page.click("#bouton-enregistrer-correction")
        page.locator("#voile-corriger").wait_for(state="hidden")
        appels = page.evaluate(
            "window.__appels.filter((appel) => appel.nom === 'corriger_facture')"
        )
        assert appels[-1]["args"][:7] == [
            3,
            "BIHR SAS",
            "F-2026-003",
            "2026-01-20",
            "90",
            "FACTURE",
            "",
        ]
        assert appels[-1]["args"][-2:] == ["2026-02-15", "2026-01-25"]

        page.click("#bouton-factures")
        page.wait_for_selector("#voile-factures:not([hidden])")
        lignes = page.locator("#liste-recherche-factures .ligne-recherche")
        lignes.nth(3).locator("button", has_text="Corriger").click()
        page.wait_for_selector("#voile-corriger:not([hidden])")
        assert page.locator("#bloc-paiement").is_hidden()
        page.click("#bouton-abandonner-correction")
        page.locator("#voile-corriger").wait_for(state="hidden")
    finally:
        page.close()


def test_ecran_mes_factures(navigateur) -> None:
    tableaux, bilan = dessiner_tableaux()
    etat = etat_interface(tableaux=tableaux, bilan=bilan, fichiers=3)
    recherche = {
        "total": 3,
        "tronque": False,
        "resultats": [
            {
                "id": 3,
                "date": "2026-12-03",
                "fournisseur": "MOTOSERVICE ALES",
                "numero": "FA-2026-118",
                "montant": 1240.5,
                "avoir": False,
                "a_pdf": True,
            },
            {
                "id": 2,
                "date": "2026-11-28",
                "fournisseur": "ASSURANCE MOTO",
                "numero": "A-7781",
                "montant": 386.2,
                "avoir": False,
                "a_pdf": True,
            },
            {
                "id": 1,
                "date": "2026-11-14",
                "fournisseur": "ADIDAS FRANCE",
                "numero": "ADI-9021",
                "montant": -129.99,
                "avoir": True,
                "a_pdf": True,
            },
        ],
    }
    page = ouvrir_interface(navigateur, etat, recherche=recherche)
    try:
        page.click("#bouton-factures")
        page.wait_for_selector("#voile-factures:not([hidden])")
        assert page.locator("#liste-recherche-factures .ligne-recherche").count() == 3
        assert page.locator("#compteur-factures").inner_text() == "Vos 3 factures, de la plus récente à la plus ancienne."
        _assert_accessibilite(page, "mes-factures")
        capture(page, "03-mes-factures.png", plein_ecran=False)
    finally:
        page.close()


def test_mes_factures_filtres_et_export(navigateur) -> None:
    tableaux, bilan = dessiner_tableaux()
    etat = etat_interface(tableaux=tableaux, bilan=bilan, fichiers=3)
    resultats = [
        {
            "id": 3,
            "date": "2026-03-03",
            "fournisseur": "MOTOSERVICE ALES",
            "numero": "FA-2026-118",
            "montant": 1240.5,
            "avoir": False,
            "a_pdf": True,
            "date_echeance": "2026-04-02",
            "date_paiement": "",
            "payee": False,
            "en_retard": False,
            "jours_retard": 0,
            "statut": "a_payer",
        },
        {
            "id": 2,
            "date": "2026-02-28",
            "fournisseur": "ACME SARL",
            "numero": "F-2026-002",
            "montant": 386.2,
            "avoir": False,
            "a_pdf": True,
            "date_echeance": "",
            "date_paiement": "",
            "payee": False,
            "en_retard": False,
            "jours_retard": 0,
            "statut": "a_payer",
        },
        {
            "id": 1,
            "date": "2026-01-14",
            "fournisseur": "BIHR SAS",
            "numero": "ADI-9021",
            "montant": -129.99,
            "avoir": True,
            "a_pdf": True,
            "date_echeance": "",
            "date_paiement": "",
            "payee": False,
            "en_retard": False,
            "jours_retard": 0,
            "statut": "avoir",
        },
    ]
    recherche = {
        "total": 3,
        "total_filtres": 3,
        "tronque": False,
        "fournisseurs": ["ACME SARL", "BIHR SAS", "MOTOSERVICE ALES"],
        "resultats": resultats,
    }
    recherche_filtree = {
        "total": 3,
        "total_filtres": 1,
        "tronque": False,
        "fournisseurs": ["ACME SARL", "BIHR SAS", "MOTOSERVICE ALES"],
        "resultats": [resultats[1]],
    }
    recherche_erreur = {
        "total": 3,
        "total_filtres": 0,
        "tronque": False,
        "fournisseurs": ["ACME SARL", "BIHR SAS", "MOTOSERVICE ALES"],
        "resultats": [],
        "erreur": "Le montant minimum doit être inférieur ou égal au montant maximum.",
    }
    page = ouvrir_interface(navigateur, etat, recherche=recherche)
    try:
        page.evaluate(
            """(rechercheInitiale) => {
              window.__recherchesFiltres = [];
              window.__reponseFiltres = null;
              window.__exportArgs = null;
              window.__reponsesApi.rechercher_dans_mes_factures = async (texte, filtres) => {
                window.__recherchesFiltres.push({
                  texte,
                  filtres: JSON.parse(JSON.stringify(filtres || {})),
                });
                return window.__reponseFiltres || rechercheInitiale;
              };
              window.__reponsesApi.exporter_selection_factures = async (texte, filtres) => {
                window.__exportArgs = [texte, JSON.parse(JSON.stringify(filtres || {}))];
                return {
                  ok: true,
                  annule: false,
                  nombre: 1,
                  chemin: "/tmp/factures.xlsx",
                  message:
                    "Export enregistré : 1 facture exportée dans « /tmp/factures.xlsx ».",
                };
              };
            }""",
            recherche,
        )
        page.click("#bouton-factures")
        page.wait_for_selector("#voile-factures:not([hidden])")
        page.wait_for_function(
            "() => window.__recherchesFiltres.length >= 1 && "
            "document.querySelectorAll('#liste-recherche-factures .ligne-recherche').length === 3"
        )
        assert page.locator("#filtre-fournisseur option").all_inner_texts() == [
            "Tous les fournisseurs",
            "ACME SARL",
            "BIHR SAS",
            "MOTOSERVICE ALES",
        ]
        assert page.locator("#filtre-fournisseur").input_value() == ""
        assert page.locator("#filtre-type option").all_inner_texts() == [
            "Tous les types",
            "Factures",
            "Avoirs",
        ]
        assert page.locator("#filtre-pdf option").all_inner_texts() == [
            "Tous",
            "PDF présent",
            "PDF introuvable",
        ]
        assert not page.locator("#bouton-exporter-factures").is_disabled()
        assert page.locator("#note-export-factures").is_hidden()
        initial = page.evaluate("window.__recherchesFiltres.at(-1)")
        assert initial["filtres"] == {
            "fournisseur": "",
            "date_debut": "",
            "date_fin": "",
            "type_document": "",
            "montant_min": "",
            "montant_max": "",
            "pdf": "",
        }
        _assert_accessibilite(page, "mes-factures-filtres")
        capture(page, "32-mes-factures-filtres.png", plein_ecran=False)

        # Tous les filtres sont envoyes ensemble, avec le texte cherche.
        page.evaluate(
            "(reponse) => { window.__reponseFiltres = reponse; }", recherche_filtree
        )
        page.select_option("#filtre-fournisseur", "ACME SARL")
        page.select_option("#filtre-type", "FACTURE")
        page.select_option("#filtre-pdf", "avec")
        page.fill("#filtre-debut", "2026-01-01")
        page.fill("#filtre-fin", "2026-01-31")
        page.fill("#filtre-montant-min", "100")
        page.fill("#filtre-montant-max", "500")
        page.wait_for_function(
            "() => window.__recherchesFiltres.at(-1).filtres.montant_min === '100' && "
            "window.__recherchesFiltres.at(-1).filtres.montant_max === '500' && "
            "window.__recherchesFiltres.at(-1).filtres.fournisseur === 'ACME SARL'"
        )
        derniere = page.evaluate("window.__recherchesFiltres.at(-1)")
        assert derniere == {
            "texte": "",
            "filtres": {
                "fournisseur": "ACME SARL",
                "date_debut": "2026-01-01",
                "date_fin": "2026-01-31",
                "type_document": "FACTURE",
                "montant_min": "100",
                "montant_max": "500",
                "pdf": "avec",
            },
        }
        assert page.locator("#compteur-factures").inner_text() == "1 facture trouvée sur 3."
        assert page.locator("#liste-recherche-factures .ligne-recherche").count() == 1
        assert "ACME SARL" in page.locator("#liste-recherche-factures").inner_text()
        assert not page.locator("#bouton-exporter-factures").is_disabled()

        # Un filtre invalide : message clair et export desactive.
        page.evaluate(
            "(reponse) => { window.__reponseFiltres = reponse; }", recherche_erreur
        )
        page.fill("#filtre-montant-min", "600")
        page.wait_for_function(
            "() => window.__recherchesFiltres.at(-1).filtres.montant_min === '600'"
        )
        note_filtres = page.locator("#note-filtres-factures")
        assert note_filtres.is_visible()
        assert (
            note_filtres.inner_text()
            == "Le montant minimum doit être inférieur ou égal au montant maximum."
        )
        assert page.locator("#compteur-factures").inner_text() == (
            "Corrigez les filtres pour afficher les factures."
        )
        assert page.locator("#liste-recherche-factures .ligne-recherche").count() == 0
        assert page.locator("#bouton-exporter-factures").is_disabled()
        _assert_accessibilite(page, "mes-factures-filtres-erreur")

        # Effacer les filtres garde le texte cherche et reactive l'export.
        page.evaluate(
            "(reponse) => { window.__reponseFiltres = reponse; }", recherche
        )
        page.fill("#champ-recherche-facture", "acme")
        page.wait_for_function(
            "() => window.__recherchesFiltres.at(-1).texte === 'acme'"
        )
        page.click("#bouton-reinitialiser-filtres")
        page.wait_for_function(
            "() => window.__recherchesFiltres.at(-1).texte === 'acme' && "
            "window.__recherchesFiltres.at(-1).filtres.montant_min === '' && "
            "window.__recherchesFiltres.at(-1).filtres.fournisseur === ''"
        )
        assert page.locator("#champ-recherche-facture").input_value() == "acme"
        assert page.locator("#filtre-fournisseur").input_value() == ""
        assert page.locator("#filtre-type").input_value() == ""
        assert page.locator("#filtre-pdf").input_value() == ""
        assert page.locator("#filtre-debut").input_value() == ""
        assert page.locator("#filtre-fin").input_value() == ""
        assert page.locator("#filtre-montant-min").input_value() == ""
        assert page.locator("#filtre-montant-max").input_value() == ""
        assert page.locator("#note-filtres-factures").is_hidden()
        assert (
            page.locator("#compteur-factures").inner_text()
            == "3 factures trouvées sur 3."
        )
        assert page.locator("#liste-recherche-factures .ligne-recherche").count() == 3
        assert not page.locator("#bouton-exporter-factures").is_disabled()
        apres_reset = page.evaluate("window.__recherchesFiltres.at(-1)")
        assert apres_reset == {
            "texte": "acme",
            "filtres": {
                "fournisseur": "",
                "date_debut": "",
                "date_fin": "",
                "type_document": "",
                "montant_min": "",
                "montant_max": "",
                "pdf": "",
            },
        }

        # Export : le texte et les filtres courants sont transmis, le message
        # de succes s'affiche, puis une nouvelle recherche l'efface.
        page.click("#bouton-exporter-factures")
        page.wait_for_function("() => window.__exportArgs !== null")
        args_export = page.evaluate("window.__exportArgs")
        assert args_export == [
            "acme",
            {
                "fournisseur": "",
                "date_debut": "",
                "date_fin": "",
                "type_document": "",
                "montant_min": "",
                "montant_max": "",
                "pdf": "",
            },
        ]
        note_export = page.locator("#note-export-factures")
        assert note_export.is_visible()
        assert note_export.inner_text() == (
            "Export enregistré : 1 facture exportée dans « /tmp/factures.xlsx »."
        )
        assert not page.locator("#bouton-exporter-factures").is_disabled()
        appels_export = page.evaluate(
            "window.__appels.filter((appel) => appel.nom === 'exporter_selection_factures')"
        )
        assert len(appels_export) == 1
        assert appels_export[0]["args"] == args_export
        page.click("#bouton-reinitialiser-filtres")
        page.wait_for_function(
            "() => document.getElementById('note-export-factures').hidden"
        )
        assert page.locator("#note-export-factures").is_hidden()

        # Fermer par Échap annule la recherche différée en attente.
        nb_recherches = page.evaluate("window.__recherchesFiltres.length")
        page.fill("#champ-recherche-facture", "brouillon")
        page.keyboard.press("Escape")
        page.wait_for_selector("#voile-factures", state="hidden")
        page.wait_for_timeout(400)
        assert page.evaluate("window.__recherchesFiltres.length") == nb_recherches
    finally:
        page.close()


def test_mails_ignores_liste_et_recuperation(navigateur) -> None:
    etat = etat_interface(fichiers=0, mails_ignores=2)
    mails_initiaux = [
        {
            "cle": "cle-gmail",
            "boite": "Gmail",
            "fournisseur": "gmail",
            "objet": "Votre commande 4821",
            "expediteur": "Boutique <boutique@example.com>",
            "date": "2026-11-06",
            "pieces": ["recu_commande.pdf"],
            "raison": "Mail déjà lu (non récupéré automatiquement)",
        },
        {
            "cle": "cle-outlook",
            "boite": "Outlook",
            "fournisseur": "outlook",
            "objet": "Renouvellement assurance",
            "expediteur": "Assurance Moto <assurance@example.com>",
            "date": "2026-11-05",
            "pieces": ["attestation.pdf", "carte.pdf"],
            "raison": "Objet ou texte sans mot-clé facture",
        },
    ]
    page = ouvrir_interface(
        navigateur,
        etat,
        reponses_api={
            "lister_mails_ignores": {
                "ok": True,
                "mails": mails_initiaux,
                "total": 2,
            }
        },
    )
    try:
        assert page.locator("#bouton-mails-ignores").is_visible()
        assert (
            page.locator("#libelle-mails-ignores").inner_text()
            == "Mails avec un PDF non retenu (2)"
        )
        page.click("#bouton-mails-ignores")
        page.wait_for_selector("#voile-mails-ignores:not([hidden])")
        page.wait_for_selector("#liste-mails-ignores .ligne-mail-ignore")
        assert (
            page.locator("#compteur-mails-ignores").inner_text()
            == "2 mails avec un PDF non retenu."
        )
        lignes = page.locator("#liste-mails-ignores .ligne-mail-ignore")
        assert lignes.count() == 2
        premiere = lignes.first.inner_text()
        assert "Gmail" in premiere
        assert "06/11/2026" in premiere
        assert "Boutique" in premiere
        assert "Votre commande 4821" in premiere
        assert "recu_commande.pdf" in premiere
        assert "déjà lu" in premiere
        assert (
            lignes.first.locator(".bouton-recuperer-mail-ignore").inner_text()
            == "Récupérer le PDF"
        )
        assert (
            lignes.first.locator(".bouton-retirer-mail-ignore").inner_text()
            == "Retirer de la liste"
        )
        assert (
            lignes.nth(1).locator(".bouton-recuperer-mail-ignore").inner_text()
            == "Récupérer les PDF"
        )
        assert (
            lignes.nth(1)
            .locator(".bouton-recuperer-mail-ignore")
            .get_attribute("aria-label")
            == "Récupérer les PDF du mail « Renouvellement assurance »"
        )
        assert (
            lignes.first.locator(".bouton-retirer-mail-ignore").get_attribute("aria-label")
            == "Retirer de la liste le mail « Votre commande 4821 »"
        )
        _assert_accessibilite(page, "mails-ignores")
        capture(page, "33-mails-ignores.png", plein_ecran=False)

        page.set_viewport_size({"width": 390, "height": 844})
        page.wait_for_timeout(100)
        boite_bouton = page.locator(".bouton-recuperer-mail-ignore").first.bounding_box()
        assert boite_bouton is not None
        assert boite_bouton["x"] >= 0
        assert boite_bouton["x"] + boite_bouton["width"] <= 390
        capture(page, "33-mails-ignores-mobile.png", plein_ecran=False)
        page.set_viewport_size({"width": 1440, "height": 1000})
        page.wait_for_timeout(100)

        page.evaluate(
            """(restant) => {
              window.__recuperations = [];
              window.__reponsesApi.recuperer_mail_ignore = async (cle) => {
                window.__recuperations.push(cle);
                if (cle === "cle-gmail") {
                  const essais = window.__recuperations.filter((c) => c === "cle-gmail").length;
                  if (essais === 1) {
                    return {
                      ok: false,
                      message: "Le PDF n'a pas pu être enregistré.",
                      etat: window.__etatMock,
                    };
                  }
                  const etatSuivant = JSON.parse(JSON.stringify(window.__etatMock));
                  etatSuivant.mails_ignores = 1;
                  etatSuivant.fichiers = 1;
                  return {
                    ok: true,
                    message: "PDF récupéré : recu_commande.pdf. Vous pouvez lancer le tri.",
                    recuperes: 1,
                    mails: [restant],
                    etat: etatSuivant,
                  };
                }
                const etatSuivant = JSON.parse(JSON.stringify(window.__etatMock));
                etatSuivant.mails_ignores = 0;
                etatSuivant.fichiers = 3;
                return {
                  ok: true,
                  message: "2 PDF récupérés : attestation.pdf, carte.pdf. Vous pouvez lancer le tri.",
                  recuperes: 2,
                  mails: [],
                  etat: etatSuivant,
                };
              };
            }""",
            mails_initiaux[1],
        )

        # Premier essai : erreur lisible, le mail reste dans la liste.
        page.locator("#liste-mails-ignores .bouton-recuperer-mail-ignore").first.click()
        page.wait_for_function(
            "() => document.getElementById('note-mails-ignores').textContent === "
            "\"Le PDF n'a pas pu être enregistré.\""
        )
        assert page.locator("#note-mails-ignores").is_visible()
        assert "est-erreur" in (
            page.locator("#note-mails-ignores").get_attribute("class") or ""
        )
        assert page.locator("#liste-mails-ignores .ligne-mail-ignore").count() == 2
        assert (
            page.locator("#liste-mails-ignores .bouton-recuperer-mail-ignore")
            .first.inner_text()
            == "Récupérer le PDF"
        )
        assert "n'a pas pu être enregistré" in page.locator("#message").inner_text()

        # Deuxième essai : le PDF est récupéré et le mail quitte la liste.
        page.locator("#liste-mails-ignores .bouton-recuperer-mail-ignore").first.click()
        page.wait_for_function(
            "() => document.querySelectorAll('#liste-mails-ignores .ligne-mail-ignore').length === 1"
        )
        assert (
            page.locator("#note-mails-ignores").inner_text()
            == "PDF récupéré : recu_commande.pdf. Vous pouvez lancer le tri."
        )
        assert not page.locator("#note-mails-ignores").evaluate(
            "(element) => element.classList.contains('est-erreur')"
        )
        assert (
            page.locator("#libelle-mails-ignores").inner_text()
            == "Mails avec un PDF non retenu (1)"
        )
        assert page.locator("#compteur").inner_text() == "1 facture prête à être triée"
        reste = page.locator("#liste-mails-ignores .ligne-mail-ignore").first.inner_text()
        assert "Outlook" in reste
        assert "attestation.pdf" in reste

        # Dernier mail : deux PDF, puis état vide.
        page.locator("#liste-mails-ignores .bouton-recuperer-mail-ignore").first.click()
        page.wait_for_function("() => !document.getElementById('vide-mails-ignores').hidden")
        assert page.locator("#liste-mails-ignores").is_hidden()
        assert page.locator("#vide-mails-ignores").is_visible()
        assert (
            page.locator("#vide-mails-ignores").inner_text()
            == "Aucun mail avec un PDF non retenu pour le moment."
        )
        assert (
            page.locator("#libelle-mails-ignores").inner_text()
            == "Mails avec un PDF non retenu"
        )
        assert page.locator("#compteur").inner_text() == "3 factures prêtes à être triées"
        assert "2 PDF récupérés" in page.locator("#note-mails-ignores").inner_text()
        assert page.evaluate("window.__recuperations") == [
            "cle-gmail",
            "cle-gmail",
            "cle-outlook",
        ]

        page.keyboard.press("Escape")
        page.wait_for_selector("#voile-mails-ignores", state="hidden")
    finally:
        page.close()


def test_mails_ignores_retirer_de_la_liste(navigateur) -> None:
    mail = {
        "cle": "cle-a-retirer",
        "boite": "Outlook",
        "fournisseur": "outlook",
        "objet": "Publicité",
        "expediteur": "Boutique <boutique@example.com>",
        "date": "2026-11-06",
        "pieces": ["catalogue.pdf"],
        "raison": "Objet ou texte sans mot-clé facture",
    }
    etat = etat_interface(mails_ignores=1)
    page = ouvrir_interface(
        navigateur,
        etat,
        reponses_api={
            "lister_mails_ignores": {"ok": True, "mails": [mail], "total": 1}
        },
    )
    try:
        page.click("#bouton-mails-ignores")
        page.wait_for_selector("#liste-mails-ignores .ligne-mail-ignore")
        page.evaluate(
            """(courant) => {
              window.__reponsesApi.retirer_mail_ignore = async (cle) => {
                window.__cleRetiree = cle;
                const etatSuivant = JSON.parse(JSON.stringify(window.__etatMock));
                etatSuivant.mails_ignores = 0;
                return {
                  ok: true,
                  message: "Mail retiré de la liste. Aucun mail n'a été modifié dans la boîte.",
                  mails: [],
                  etat: etatSuivant,
                };
              };
            }""",
            mail,
        )
        page.click(".bouton-retirer-mail-ignore")
        page.wait_for_function(
            "() => !document.getElementById('vide-mails-ignores').hidden"
        )
        assert page.evaluate("window.__cleRetiree") == "cle-a-retirer"
        assert page.locator("#liste-mails-ignores").is_hidden()
        assert page.locator("#vide-mails-ignores").is_visible()
        assert (
            page.locator("#note-mails-ignores").inner_text()
            == "Mail retiré de la liste. Aucun mail n'a été modifié dans la boîte."
        )
        assert "n'a été modifié" in page.locator("#message").inner_text()
        assert (
            page.locator("#libelle-mails-ignores").inner_text()
            == "Mails avec un PDF non retenu"
        )
        appels = page.evaluate(
            "window.__appels.filter((appel) => appel.nom === 'retirer_mail_ignore')"
        )
        assert len(appels) == 1
        assert appels[0]["args"] == ["cle-a-retirer"]
    finally:
        page.close()


def test_mails_ignores_liste_vide_et_fermeture(navigateur) -> None:
    etat = etat_interface(mails_ignores=0)
    page = ouvrir_interface(
        navigateur,
        etat,
        reponses_api={
            "lister_mails_ignores": {"ok": True, "mails": [], "total": 0}
        },
    )
    try:
        page.click("#bouton-mails-ignores")
        page.wait_for_selector("#voile-mails-ignores:not([hidden])")
        page.wait_for_function(
            "() => !document.getElementById('vide-mails-ignores').hidden"
        )
        assert page.locator("#liste-mails-ignores").is_hidden()
        assert (
            page.locator("#vide-mails-ignores").inner_text()
            == "Aucun mail avec un PDF non retenu pour le moment."
        )
        assert page.locator("#compteur-mails-ignores").inner_text() == ""
        assert (
            page.locator("#libelle-mails-ignores").inner_text()
            == "Mails avec un PDF non retenu"
        )
        _assert_accessibilite(page, "mails-ignores-vide")
        capture(page, "34-mails-ignores-vide.png", plein_ecran=False)

        page.keyboard.press("Escape")
        page.wait_for_selector("#voile-mails-ignores", state="hidden")
        assert (
            page.evaluate("document.activeElement && document.activeElement.id")
            == "bouton-mails-ignores"
        )
    finally:
        page.close()


def test_corriger_taux_tva_facture_signalee(navigateur) -> None:
    tableaux, bilan = dessiner_tableaux()
    etat = etat_interface(tableaux=tableaux, bilan=bilan, fichiers=1)
    recherche = {
        "total": 1,
        "tronque": False,
        "resultats": [
            {
                "id": 7,
                "date": "2026-02-03",
                "fournisseur": "HOTEL DU MIDI",
                "numero": "H-2026-007",
                "montant": 108.5,
                "avoir": False,
                "a_pdf": True,
                "taux_sans_compte": [8.5],
            }
        ],
    }
    page = ouvrir_interface(navigateur, etat, recherche=recherche)
    try:
        page.click("#bouton-factures")
        page.wait_for_selector("#voile-factures:not([hidden])")
        assert page.locator(".etiquette-tva").inner_text() == "TVA à corriger"
        capture(page, "05-mes-factures-tva.png", plein_ecran=False)
        page.locator(
            "#liste-recherche-factures .ligne-recherche"
        ).first.locator("button", has_text="Corriger").click()
        page.wait_for_selector("#voile-corriger:not([hidden])")

        assert page.locator("#bloc-taux-tva").is_visible()
        assert "8,5 %" in page.locator("#note-taux-tva").inner_text()
        assert page.locator("#corriger-taux-tva option").all_inner_texts() == [
            "Garder le taux actuel",
            "20 %",
            "10 %",
            "5,5 %",
            "2,1 %",
        ]
        _assert_accessibilite(page, "corriger-taux-tva")
        capture(page, "05-corriger-taux-tva.png", plein_ecran=False)

        page.select_option("#corriger-taux-tva", "20")
        page.click("#bouton-enregistrer-correction")
        page.locator("#voile-corriger").wait_for(state="hidden")
        appels = page.evaluate(
            "window.__appels.filter((appel) => appel.nom === 'corriger_facture')"
        )
        assert appels[-1]["args"][-1] == "20"
    finally:
        page.close()


def test_corriger_taux_tva_cache_pour_facture_valide(navigateur) -> None:
    tableaux, bilan = dessiner_tableaux()
    etat = etat_interface(tableaux=tableaux, bilan=bilan, fichiers=1)
    recherche = {
        "total": 1,
        "tronque": False,
        "resultats": [
            {
                "id": 8,
                "date": "2026-02-04",
                "fournisseur": "ACME SARL",
                "numero": "F-2026-008",
                "montant": 120.0,
                "avoir": False,
                "a_pdf": True,
                "taux_sans_compte": [],
            }
        ],
    }
    page = ouvrir_interface(navigateur, etat, recherche=recherche)
    try:
        page.click("#bouton-factures")
        page.wait_for_selector("#voile-factures:not([hidden])")
        assert page.locator(".etiquette-tva").count() == 0
        page.locator(
            "#liste-recherche-factures .ligne-recherche"
        ).first.locator("button", has_text="Corriger").click()
        page.wait_for_selector("#voile-corriger:not([hidden])")
        assert page.locator("#bloc-taux-tva").is_hidden()
    finally:
        page.close()


def test_erreurs_et_avertissements(navigateur) -> None:
    tableaux, _ = dessiner_tableaux()
    bilan = {
        "factures": 2,
        "doublons": 1,
        "a_verifier": 2,
        "avertissements": [
            "Le tableau Excel « Suivi général » était ouvert : fermez-le puis relancez un tri.",
            "Une facture n'a pas pu être lue : vérifiez-la dans le dossier « À vérifier ».",
        ],
    }
    etat = etat_interface(tableaux=tableaux, bilan=bilan, fichiers=1)
    page = ouvrir_interface(navigateur, etat)
    try:
        assert page.locator("#resultat-a-verifier").inner_text() == "2"
        assert page.locator("#bandeau-avertissements").is_visible()
        assert page.locator("#bouton-a-verifier").is_visible()
        assert page.locator("#liste-avertissements li").count() == 2
        page.evaluate(
            "window.triErreur({message: 'La connexion à la boîte mail a échoué.'})"
        )
        assert page.locator("#message").is_visible()
        assert "La connexion à la boîte mail a échoué." in page.locator(
            "#message"
        ).inner_text()
        assert "connexion" in page.locator("#journal").inner_text()
        _assert_accessibilite(page, "erreurs-message")
        capture(page, "04-erreurs.png")
    finally:
        page.close()


def test_facture_taux_sans_compte_signalee_dans_interface(navigateur) -> None:
    alerte = (
        "Facture HOTEL DU MIDI n° H-2026-007 du 03/02/2026 : taux de TVA 8,5 % "
        "sans compte comptable. Elle peut bloquer l'export comptable ; "
        "vérifiez-la, corrigez son taux de TVA ou annulez-la dans « Mes factures »."
    )
    page = ouvrir_interface(
        navigateur, etat_interface(avertissements_factures=[alerte])
    )
    try:
        bandeau = page.locator("#bandeau-avertissements")
        assert bandeau.is_visible()
        assert page.locator("#liste-avertissements li").count() == 1
        texte = bandeau.inner_text()
        assert "HOTEL DU MIDI" in texte
        assert "8,5 %" in texte
        assert "export comptable" in texte
        _assert_accessibilite(page, "alerte-taux-sans-compte")

        # Le controle disparait quand la facture n'est plus en base.
        page.evaluate(
            "appliquerEtat(Object.assign({}, window.__etatMock, "
            "{avertissements_factures: []}))"
        )
        assert page.locator("#bandeau-avertissements").is_hidden()
    finally:
        page.close()


def test_alertes_echec_export_visibles_dans_interface(navigateur) -> None:
    alertes = [
        "Le dossier du comptable n'a pas pu être entièrement mis à jour. "
        "L'ancien dossier est conservé. Détail : Le disque est plein.",
        "Le classeur « suivi_factures.xlsx » n'a pas pu être copié dans le dossier "
        "comptable : Un fichier est ouvert ou protégé ; fermez Excel puis relancez le tri.",
        "Le PDF de la facture « F-2026-001 » est introuvable dans le dossier de rangement.",
    ]
    page = ouvrir_interface(navigateur, etat_interface())
    try:
        page.evaluate(
            """(avertissements) => window.triTermine({
              factures: 1,
              doublons: 0,
              a_verifier: 0,
              simulation: false,
              arrete: false,
              avertissements
            })""",
            alertes,
        )
        bandeau = page.locator("#bandeau-avertissements")
        assert bandeau.is_visible()
        assert page.locator("#liste-avertissements li").count() == len(alertes)
        texte = bandeau.inner_text()
        for attendu in ("disque est plein", "Excel", "introuvable"):
            assert attendu in texte
        assert "points restent à vérifier" in page.locator(
            "#sous-titre-resultat"
        ).inner_text()
        message = page.locator("#message")
        assert message.is_visible()
        assert "points restent à vérifier" in message.inner_text()

        # Une alerte d'archives s'ajoute sans effacer les alertes de l'export.
        page.evaluate(
            """window.avertissementsArchives({
              avertissements: ["PDF non conforme pour la facture F-2 : PDF tronqué."]
            })"""
        )
        assert page.locator("#liste-avertissements li").count() == len(alertes) + 1
        texte = bandeau.inner_text()
        for attendu in ("disque est plein", "Excel", "introuvable", "tronqué"):
            assert attendu in texte

        # Le rafraichissement d'etat, sans avertissements, ne masque pas le bandeau.
        page.evaluate("appliquerEtat(window.__etatMock)")
        assert bandeau.is_visible()
        assert page.locator("#liste-avertissements li").count() == len(alertes) + 1
        _assert_accessibilite(page, "alertes-export")
    finally:
        page.close()


def test_coupure_export_visible_dans_interface(navigateur) -> None:
    alerte = (
        "L'exportation du dossier comptable a été interrompue. "
        "L'ancien dossier du comptable est conservé."
    )
    page = ouvrir_interface(navigateur, etat_interface())
    try:
        page.evaluate("reinitialiserJournal()")
        page.evaluate(
            """(message) => window.triErreur({
              message,
              interruption: true
            })""",
            alerte,
        )
        assert page.locator("#bandeau-avertissements").is_visible()
        assert page.locator("#liste-avertissements li").count() == 1
        assert alerte in page.locator("#liste-avertissements").inner_text()
        assert "interrompu" in page.locator("#sous-titre-resultat").inner_text()
        message = page.locator("#message")
        assert message.is_visible()
        assert alerte in message.inner_text()
        assert page.locator("#bouton-lancer").is_enabled()
        _assert_accessibilite(page, "coupure-export")
    finally:
        page.close()


def test_sauvegarde_hebdomadaire_en_echec(navigateur) -> None:
    page = ouvrir_interface(navigateur, etat_interface())
    try:
        page.evaluate(
            """window.messageSauvegarde({
              texte: "La sauvegarde hebdomadaire n'a pas pu être créée. Vérifiez l'espace libre du disque."
            })"""
        )
        message = page.locator("#message")
        assert message.is_visible()
        assert "sauvegarde hebdomadaire" in message.inner_text()
        _assert_accessibilite(page, "sauvegarde-echouee")
        # Le bandeau est fixe : c'est le viewport qui compte, pas la page entière.
        capture(page, "09-sauvegarde-echouee.png", plein_ecran=False)
    finally:
        page.close()


@pytest.mark.parametrize(
    ("cle", "nom", "fichier"),
    [
        ("import", "aide-import", "10-aide-import.png"),
        ("sauvegarde", "aide-sauvegarde", "11-aide-sauvegarde.png"),
    ],
)
def test_aide_sans_titre_saute(
    navigateur, cle: str, nom: str, fichier: str
) -> None:
    page = ouvrir_interface(navigateur, etat_interface())
    try:
        page.locator(f'.bouton-info[data-aide="{cle}"]').click()
        page.wait_for_selector("#voile-aide:not([hidden])")
        # Les sous-titres suivent le titre h2 de la fenetre : niveau 3, pas 4.
        assert page.locator("#corps-aide h4").count() == 0
        assert page.locator("#corps-aide h3").count() > 0
        _assert_accessibilite(page, nom)
        capture(page, fichier, plein_ecran=False)
    finally:
        page.close()


def test_aide_sauvegarde_dit_quand_la_copie_se_fait(navigateur) -> None:
    page = ouvrir_interface(navigateur, etat_interface())
    try:
        page.locator('.bouton-info[data-aide="sauvegarde"]').click()
        page.wait_for_selector("#voile-aide:not([hidden])")
        texte = page.locator("#corps-aide").inner_text()
        assert "sans attendre une ouverture ou un tri" in texte
        assert "pendant le tri" not in texte
    finally:
        page.close()


def test_la_copie_de_fond_met_a_jour_l_etat(navigateur) -> None:
    page = ouvrir_interface(navigateur, etat_interface())
    try:
        page.evaluate(
            """
            window.__etatMock.sauvegarde.sauvegarde_texte =
              "Dernière sauvegarde : maintenant.";
            window.sauvegardeCreee({texte: "Sauvegarde hebdomadaire créée."});
            """
        )
        page.wait_for_function(
            "document.getElementById('detail-sauvegarde').textContent"
            ".includes('maintenant')"
        )
        assert (
            "Sauvegarde hebdomadaire créée."
            in page.locator("#message").inner_text()
        )
    finally:
        page.close()


def test_reglage_de_copie_externe(navigateur) -> None:
    etat = etat_interface()
    etat["reglages"]["dossier_copie_sauvegardes"] = "/Volumes/Sauvegarde/Factures"
    page = ouvrir_interface(navigateur, etat)
    try:
        detail = page.locator("#detail-copie-sauvegarde").inner_text()
        assert "/Volumes/Sauvegarde/Factures" in detail
        assert page.locator("#bouton-oublier-copie").is_visible()
        assert page.locator("#bouton-choisir-copie").is_visible()
        assert page.locator("#bouton-enregistrer-cle").is_visible()
        _assert_accessibilite(page, "copie-externe")
    finally:
        page.close()


def test_le_resultat_de_la_copie_s_affiche(navigateur) -> None:
    page = ouvrir_interface(navigateur, etat_interface())
    try:
        page.evaluate(
            """() => window.copieSauvegarde({
                ok: true,
                message: "Copie externe terminée.",
            })"""
        )
        assert "Copie externe terminée." in page.locator("#message").inner_text()
        _assert_accessibilite(page, "resultat-copie")
    finally:
        page.close()


def test_bouton_arret_du_tri(navigateur) -> None:
    tableaux, bilan = dessiner_tableaux(nombre=2)
    etat = etat_interface(tableaux=tableaux, bilan=bilan, fichiers=2)
    page = ouvrir_interface(navigateur, etat)
    try:
        page.click("#bouton-lancer")
        page.wait_for_selector("#bouton-arreter-tri:not([hidden])")
        assert page.locator("#bouton-arreter-tri").is_enabled()
        assert page.locator("#bouton-lancer").is_disabled()
        assert page.locator("#bouton-arreter-tri").inner_text() == "Arrêter le tri"
        assert page.get_by_role("button", name="Arrêter le tri").count() == 1
        _assert_accessibilite(page, "bouton-arret")
        capture(page, "05-bouton-arret-du-tri.png")

        page.click("#bouton-arreter-tri")
        page.wait_for_function(
            "() => window.__appels.some((appel) => appel.nom === 'arreter_tri')"
        )
        assert page.locator("#bouton-arreter-tri").inner_text() == "Arrêt en cours…"
        assert page.locator("#message").is_visible()
        _assert_accessibilite(page, "arret-demande")
        capture(page, "06-arret-du-tri.png")

        page.evaluate(
            """
            window.triTermine({
              factures: 1,
              doublons: 0,
              a_verifier: 0,
              simulation: false,
              arrete: true,
              avertissements: []
            })
            """
        )
        assert "Tri arrêté" in page.locator("#sous-titre-resultat").inner_text()
        assert page.locator("#bouton-arreter-tri").is_hidden()
        assert page.locator("#bouton-lancer").is_enabled()
    finally:
        page.close()


def test_bouton_a_verifier_affiche_pendant_le_tri(navigateur) -> None:
    tableaux, bilan = dessiner_tableaux(nombre=2)
    bilan["a_verifier"] = 2
    etat = etat_interface(tableaux=tableaux, bilan=bilan, fichiers=2)
    page = ouvrir_interface(navigateur, etat)
    try:
        assert page.locator("#bouton-a-verifier").is_visible()
        page.click("#bouton-lancer")
        page.wait_for_selector("#bouton-arreter-tri:not([hidden])")
        assert page.locator("#bouton-a-verifier").is_hidden()
        assert page.locator("#bouton-reessayer-verifier").is_hidden()

        page.evaluate(
            """window.surEvenement({
                nature: "anomalie",
                fichier: "facture.pdf",
                message: "Placée dans À vérifier"
            })"""
        )
        assert page.locator("#resultat-a-verifier").inner_text() == "1"
        assert page.locator("#bouton-a-verifier").is_visible()
        assert page.locator("#bouton-reessayer-verifier").is_visible()
        assert page.locator("#bouton-arreter-tri").is_visible()
    finally:
        page.close()


def test_ecran_de_restauration(navigateur) -> None:
    etat = etat_interface()
    page = ouvrir_interface(navigateur, etat)
    try:
        page.click("#bouton-restaurer")
        page.wait_for_selector("#voile-restauration:not([hidden])")
        page.wait_for_selector("#resume-sauvegarde.est-valide")
        assert page.locator("#choix-sauvegarde option").count() == 1
        assert page.locator("#bouton-restaurer-temporaire").is_disabled()

        page.check("#confirmation-restauration")
        page.wait_for_function(
            "() => !document.querySelector('#bouton-restaurer-temporaire').disabled"
        )
        page.uncheck("#confirmation-restauration")
        assert page.locator("#bouton-restaurer-temporaire").is_disabled()
        page.check("#confirmation-restauration")
        page.wait_for_function(
            "() => !document.querySelector('#bouton-restaurer-temporaire').disabled"
        )
        page.click("#bouton-restaurer-temporaire")
        page.wait_for_selector("#resultat-restauration:not([hidden])")
        assert "Les données actuelles n'ont pas été modifiées" in (
            page.locator("#texte-resultat-restauration").inner_text()
        )
        assert page.locator("#bouton-ouvrir-restauration").is_visible()
        _assert_accessibilite(page, "restauration")
        capture(page, "07-restauration.png", plein_ecran=False)
        page.click("#bouton-fermer-restauration-pied")
        page.wait_for_selector("#voile-restauration", state="hidden")
    finally:
        page.close()


def test_restauration_refuse_un_dossier_sans_manifeste(
    navigateur, tmp_path: Path
) -> None:
    """Un dossier sans manifeste est écarté clairement, sans détail technique."""
    dossier = tmp_path / "2026-12-09"
    dossier.mkdir()
    refus = refus_manifeste_absent(dossier)
    # Garde-fou : sans refus, le mock validerait ce dossier à tort.
    assert refus["ok"] is False

    sans_manifeste = {
        "date": "2026-12-09",
        "date_texte": "09/12/2026",
        "chemin": str(dossier),
        "fichiers": 0,
        "chiffree": False,
    }
    page = ouvrir_interface(
        navigateur,
        etat_interface(),
        sauvegardes=[dict(SAUVEGARDE_FICTIVE), sans_manifeste],
        refus_verifications={str(dossier): refus},
    )
    try:
        page.click("#bouton-restaurer")
        page.wait_for_selector("#voile-restauration:not([hidden])")
        # La sauvegarde valide est vérifiée en premier : le bouton peut s'ouvrir.
        page.wait_for_selector("#resume-sauvegarde.est-valide")
        page.check("#confirmation-restauration")
        page.wait_for_function(
            "() => !document.querySelector('#bouton-restaurer-temporaire').disabled"
        )

        # Même écran, autre dossier : le refus doit de nouveau tout verrouiller.
        page.select_option("#choix-sauvegarde", str(dossier))
        page.wait_for_selector("#resume-sauvegarde.est-invalide")
        resume = page.locator("#resume-sauvegarde")
        texte = resume.inner_text()
        assert resume.is_visible()
        # Le message exact de l'application : aucun détail technique en plus.
        assert texte == refus["message"]
        assert "manifeste" in texte.lower()
        assert "introuvable" in texte.lower()
        # Le vrai rouge des messages d'alerte (jeton --rouge), jamais le gris
        # du texte courant ni l'ancien orange-brun.
        couleur = resume.evaluate("(element) => getComputedStyle(element).color")
        assert couleur == "rgb(180, 35, 24)"

        # Le refus décoche la confirmation et interdit la copie.
        assert not page.locator("#confirmation-restauration").is_checked()
        page.check("#confirmation-restauration")
        assert page.locator("#bouton-restaurer-temporaire").is_disabled()
        assert page.locator("#resultat-restauration").is_hidden()
        assert page.locator("#bouton-ouvrir-restauration").is_hidden()
        appels = page.evaluate("() => window.__appels.map((appel) => appel.nom)")
        assert "restaurer_sauvegarde" not in appels

        _assert_accessibilite(page, "restauration-manifeste-introuvable")
        capture(page, "08-restauration-manifeste-introuvable.png", plein_ecran=False)
    finally:
        page.close()


def test_restauration_ignore_une_verification_perimee(navigateur) -> None:
    ancienne = dict(SAUVEGARDE_FICTIVE)
    recente = {
        **SAUVEGARDE_FICTIVE,
        "date": "2026-12-07",
        "date_texte": "07/12/2026",
        "chemin": "/Users/camille/Factures/sauvegardes/2026-12-07",
        "fichiers": 98,
    }
    page = ouvrir_interface(
        navigateur,
        etat_interface(),
        sauvegardes=[ancienne, recente],
        delai_verification=500,
    )
    try:
        page.click("#bouton-restaurer")
        page.wait_for_function(
            "() => document.querySelectorAll('#choix-sauvegarde option').length === 2"
        )
        # Change de sauvegarde avant la fin de la vérification de la première.
        page.select_option(
            "#choix-sauvegarde",
            "/Users/camille/Factures/sauvegardes/2026-12-07",
        )
        page.wait_for_selector("#resume-sauvegarde.est-valide")
        texte = page.locator("#resume-sauvegarde").inner_text()
        assert "2026-12-07" in texte
        assert "2026-12-14" not in texte
        page.check("#confirmation-restauration")
        page.wait_for_function(
            "() => !document.querySelector('#bouton-restaurer-temporaire').disabled"
        )
    finally:
        page.close()


def test_accessibilite_des_ecrans(navigateur) -> None:
    tableaux, bilan = dessiner_tableaux()
    etats = [
        ("vide", etat_interface()),
        ("factures", etat_interface(tableaux=tableaux, bilan=bilan, fichiers=3)),
        (
            "erreurs",
            etat_interface(
                tableaux=tableaux,
                bilan={
                    "factures": 2,
                    "doublons": 1,
                    "a_verifier": 2,
                    "avertissements": ["Une facture est à vérifier."],
                },
            ),
        ),
    ]
    for nom, etat in etats:
        page = ouvrir_interface(navigateur, etat)
        try:
            _assert_accessibilite(page, nom)
        finally:
            page.close()


_MOTIF_TVA_85 = (
    "Taux de TVA 8.5 % sans compte comptable : "
    "vérifiez le taux ou ajoutez son compte."
)
_MOTIF_DEVISE_GBP = (
    "devise étrangère (GBP) : seules les factures en euros sont comptabilisées"
)
_MOTIF_MONTANTS = (
    "Contrôle mathématique en échec : HT (100.00) + TVA (20.00) = 120.00, "
    "TTC lu = 130.00, écart = 10.00 € (tolérance 0.02 €)"
)
_LIGNE_TVA_85 = ["2026-01-16", "HOTEL", "F-2", 100, 8.5, 108.5, "EUR"]
_LIGNE_DEVISE_GBP = ["2026-01-16", "LONDON", "F-2", 100, 20, 120, "GBP"]
_LIGNE_MONTANTS = ["2026-01-16", "ERREUR", "F-2", 100, 20, 130, "EUR"]


def _bilan_import_avec_refus(
    tmp_path: Path,
    lignes_refusees: list[list[object]],
    *,
    avec_facture_valide: bool = True,
) -> dict:
    fichier = tmp_path / "factures.xlsx"
    classeur = Workbook()
    feuille = classeur.active
    feuille.append(["Date", "Fournisseur", "N°", "HT", "TVA", "TTC", "Devise"])
    if avec_facture_valide:
        feuille.append(["2026-01-15", "ACME", "F-1", 100, 20, 120, "EUR"])
    for ligne in lignes_refusees:
        feuille.append(ligne)
    classeur.save(fichier)
    classeur.close()
    return import_excel.importer(fichier, BaseFactures(tmp_path / "factures.db"))


def _reponse_import(etat: dict, bilan: dict) -> dict:
    return {"ok": True, "etat": etat, "import": bilan}


@pytest.mark.parametrize(
    ("ligne_refusee", "motif", "avec_facture_valide"),
    [
        (_LIGNE_TVA_85, _MOTIF_TVA_85, True),
        (_LIGNE_DEVISE_GBP, _MOTIF_DEVISE_GBP, True),
        (_LIGNE_MONTANTS, _MOTIF_MONTANTS, True),
        (_LIGNE_TVA_85, _MOTIF_TVA_85, False),
    ],
)
def test_import_excel_refuse_affiche_le_motif_exact(
    navigateur,
    tmp_path: Path,
    ligne_refusee: list[object],
    motif: str,
    avec_facture_valide: bool,
) -> None:
    """Un import avec une ligne refusee affiche le motif exact du refus."""
    bilan = _bilan_import_avec_refus(
        tmp_path, [ligne_refusee], avec_facture_valide=avec_facture_valide
    )
    assert bilan["ajoutees"] == (1 if avec_facture_valide else 0)
    assert bilan["refusees"] == 1
    assert bilan["motifs_refuses"] == [motif]

    etat = etat_interface()
    page = ouvrir_interface(
        navigateur, etat, reponse_import=_reponse_import(etat, bilan)
    )
    try:
        page.locator("#bouton-importer-excel").click()
        page.wait_for_selector("#resultat-import:not([hidden])")
        zone = page.locator("#resultat-import")
        assert zone.get_attribute("role") == "status"
        assert zone.get_attribute("aria-live") == "polite"
        sans_point_final = motif[:-1] if motif.endswith(".") else motif
        debut = (
            "Import terminé : 1 facture ajoutée, 1 ligne refusée : "
            if avec_facture_valide
            else "Import terminé : Aucune nouvelle facture, 1 ligne refusée : "
        )
        assert zone.inner_text() == debut + sans_point_final + "."
        assert page.evaluate(
            "window.__appels.some((appel) => appel.nom === 'importer_tableau')"
        )
    finally:
        page.close()


def test_import_excel_plusieurs_refus_affiche_chaque_motif(
    navigateur, tmp_path: Path
) -> None:
    """Plusieurs lignes refusees affichent chaque motif, sans doublon."""
    bilan = _bilan_import_avec_refus(
        tmp_path, [_LIGNE_TVA_85, _LIGNE_DEVISE_GBP]
    )
    assert bilan["ajoutees"] == 1
    assert bilan["refusees"] == 2
    assert bilan["motifs_refuses"] == [_MOTIF_TVA_85, _MOTIF_DEVISE_GBP]

    etat = etat_interface()
    page = ouvrir_interface(
        navigateur, etat, reponse_import=_reponse_import(etat, bilan)
    )
    try:
        page.locator("#bouton-importer-excel").click()
        page.wait_for_selector("#resultat-import:not([hidden])")
        assert page.locator("#resultat-import").inner_text() == (
            "Import terminé : 1 facture ajoutée, 2 lignes refusées : "
            + _MOTIF_TVA_85[:-1]
            + " ; "
            + _MOTIF_DEVISE_GBP
            + "."
        )
    finally:
        page.close()


def test_import_excel_annulation_conserve_bilan_et_erreur_l_efface(
    navigateur, tmp_path: Path
) -> None:
    """Annuler garde le dernier bilan ; une erreur ou une panne l'efface."""
    bilan = _bilan_import_avec_refus(tmp_path, [_LIGNE_TVA_85])
    etat = etat_interface()
    page = ouvrir_interface(
        navigateur, etat, reponse_import=_reponse_import(etat, bilan)
    )
    try:
        bouton = page.locator("#bouton-importer-excel")
        zone = page.locator("#resultat-import")

        bouton.click()
        page.wait_for_selector("#resultat-import:not([hidden])")
        texte_bilan = zone.inner_text()
        assert texte_bilan.startswith("Import terminé")

        # Annulation du selecteur : le dernier bilan reste lisible.
        page.evaluate("window.__reponseImport = { etat: window.__etatMock }")
        bouton.click()
        page.wait_for_function(
            "() => window.__appels.filter((appel) => appel.nom === "
            "'importer_tableau').length === 2 && "
            "!document.querySelector('#bouton-importer-excel').disabled"
        )
        assert zone.is_visible()
        assert zone.inner_text() == texte_bilan

        # Erreur signalee par l'application : le bilan est remplace par le message.
        page.evaluate(
            """() => {
              window.__reponseImport = {
                ok: false,
                message: "Le tableau n'a pas pu être importé : accès refusé.",
                etat: window.__etatMock,
              };
            }"""
        )
        bouton.click()
        page.wait_for_function(
            "() => window.__appels.filter((appel) => appel.nom === "
            "'importer_tableau').length === 3 && "
            "!document.querySelector('#bouton-importer-excel').disabled"
        )
        message = page.locator("#message")
        assert message.is_visible()
        assert "accès refusé" in message.inner_text()
        assert zone.is_hidden()
        assert zone.inner_text() == ""

        # Nouveau bilan, puis panne de l'appel : le bilan est aussi efface.
        page.evaluate(
            """(bilan) => {
              window.__reponseImport = {
                ok: true,
                etat: window.__etatMock,
                import: bilan,
              };
            }""",
            bilan,
        )
        bouton.click()
        page.wait_for_selector("#resultat-import:not([hidden])")
        assert "Import terminé" in zone.inner_text()

        page.evaluate(
            """window.pywebview.api = {
              importer_tableau: async () => { throw new Error("panne"); },
            }"""
        )
        bouton.click()
        page.wait_for_function(
            "() => document.querySelector('#message').textContent"
            ".includes(\"n'a pas pu être lu\")"
        )
        assert page.locator("#message").is_visible()
        assert zone.is_hidden()
        assert zone.inner_text() == ""
    finally:
        page.close()


def _facture_en_attente(
    identifiant: int,
    fournisseur: str,
    numero: str,
    montant: float,
    motifs: list[str],
    *,
    date: str = "2026-12-03",
    taux_sans_compte: list[float] | None = None,
) -> dict:
    return {
        "id": identifiant,
        "date": date,
        "fournisseur": fournisseur,
        "numero": numero,
        "montant": montant,
        "avoir": False,
        "type": "FACTURE",
        "numero_origine": "",
        "destinataire": "",
        "siren": "",
        "numero_tva": "",
        "iban": "",
        "motifs": motifs,
        "a_pdf": True,
        "taux_sans_compte": taux_sans_compte or [],
    }


def test_validation_humaine_parcours(navigateur) -> None:
    facture_haute = _facture_en_attente(
        11,
        "MOTOSERVICE ALES",
        "FA-2026-201",
        2500.0,
        [
            "Montant élevé (2 500,00 €, plus de 2 000,00 €) : vérifiez la "
            "facture avant de la comptabiliser."
        ],
    )
    facture_tva = _facture_en_attente(
        12,
        "HOTEL DU MIDI",
        "H-2026-008",
        108.5,
        ["Taux de TVA 8.5 % sans compte comptable : vérifiez le taux ou ajoutez son compte."],
        date="2026-12-04",
        taux_sans_compte=[8.5],
    )
    facture_assurance = _facture_en_attente(
        13,
        "ASSURANCE MOTO",
        "A-2026-7781",
        3000.0,
        ["Montant élevé (3 000,00 €, plus de 2 000,00 €) : vérifiez la "
         "facture avant de la comptabiliser."],
        date="2026-12-05",
    )
    etat_depart = etat_interface(
        a_valider=3, bilan={"factures": 0, "doublons": 0, "a_verifier": 1}
    )
    page = ouvrir_interface(
        navigateur,
        etat_depart,
        factures_a_valider={
            "total": 3,
            "factures": [facture_haute, facture_tva, facture_assurance],
        },
    )
    try:
        assert page.locator("#resultat-a-valider").inner_text() == "3"
        assert page.locator("#resultat-a-verifier").inner_text() == "1"
        assert "restée à vérifier dans le dossier" in page.locator(
            "#libelle-a-verifier"
        ).inner_text()
        assert "avant comptabilisation" in page.locator("#libelle-a-valider").inner_text()
        assert page.locator("#bouton-valider-factures").is_visible()
        page.click("#bouton-valider-factures")
        page.wait_for_selector("#voile-validation:not([hidden])")
        page.wait_for_function(
            "() => document.querySelectorAll('#liste-validation .ligne-validation').length === 3"
        )
        assert "MOTOSERVICE ALES" in page.locator("#liste-validation").inner_text()
        assert "Montant élevé" in page.locator("#liste-validation").inner_text()
        _assert_accessibilite(page, "validation")
        capture(page, "validation-factures.png", plein_ecran=False)

        # 1. Corriger la facture au taux de TVA inconnu, puis la valider.
        etat_deux = etat_interface(a_valider=2)
        page.evaluate(
            """([etat, reponses]) => {
              window.__etatMock = etat;
              Object.assign(window.__reponsesApi, reponses);
            }""",
            [
                etat_deux,
                {
                    "lister_factures_a_valider": {
                        "total": 2,
                        "factures": [facture_haute, facture_assurance],
                    },
                    "corriger_facture_a_valider": {
                        "ok": True,
                        "message": "La facture est corrigée avec le taux de TVA de 20 % et validée.",
                        "etat": etat_deux,
                    },
                },
            ],
        )
        page.locator("#liste-validation .ligne-validation").nth(1).locator(
            '[data-action="corriger"]'
        ).click()
        page.wait_for_selector("#voile-corriger:not([hidden])")
        assert "avant de la valider" in page.locator("#titre-corriger").inner_text()
        assert page.locator("#corriger-fournisseur").input_value() == "HOTEL DU MIDI"
        assert page.locator("#bloc-taux-tva").is_visible()
        assert page.locator("#bloc-identite").is_visible()
        assert page.locator("#corriger-iban").input_value() == ""
        page.select_option("#corriger-taux-tva", "20")
        page.click("#bouton-enregistrer-correction")
        page.wait_for_selector("#voile-corriger", state="hidden")
        page.wait_for_selector("#voile-validation:not([hidden])")
        page.wait_for_function(
            "() => document.querySelectorAll('#liste-validation .ligne-validation').length === 2"
        )
        assert page.locator("#resultat-a-valider").inner_text() == "2"
        appels = page.evaluate("window.__appels")
        appel_correction = next(
            appel
            for appel in appels
            if appel["nom"] == "corriger_facture_a_valider"
        )
        assert appel_correction["args"][0] == 12
        assert appel_correction["args"][6] == "20"
        assert appel_correction["args"][7] == ""
        assert appel_correction["args"][8:12] == ["", "", "", ""]

        # 2. Refuser une facture : son PDF ne sera pas comptabilisé.
        etat_un = etat_interface(a_valider=1)
        page.evaluate(
            """([etat, reponses]) => {
              window.__etatMock = etat;
              Object.assign(window.__reponsesApi, reponses);
            }""",
            [
                etat_un,
                {
                    "lister_factures_a_valider": {
                        "total": 1,
                        "factures": [facture_assurance],
                    },
                    "refuser_facture": {
                        "ok": True,
                        "message": "La facture est refusée : elle ne sera pas comptabilisée.",
                        "etat": etat_un,
                    },
                },
            ],
        )
        page.locator("#liste-validation .ligne-validation").first.locator(
            '[data-action="refuser"]'
        ).click()
        page.wait_for_selector("#voile-refuser:not([hidden])")
        assert "MOTOSERVICE ALES" in page.locator("#texte-refuser").inner_text()
        page.click("#bouton-confirmer-refus")
        page.wait_for_selector("#voile-refuser", state="hidden")
        page.wait_for_selector("#voile-validation:not([hidden])")
        page.wait_for_function(
            "() => document.querySelectorAll('#liste-validation .ligne-validation').length === 1"
        )
        assert page.locator("#resultat-a-valider").inner_text() == "1"

        # 3. Valider la dernière facture.
        etat_zero = etat_interface(a_valider=0)
        page.evaluate(
            """([etat, reponses]) => {
              window.__etatMock = etat;
              Object.assign(window.__reponsesApi, reponses);
            }""",
            [
                etat_zero,
                {
                    "valider_facture": {
                        "ok": True,
                        "message": "La facture est validée. Les tableaux et le dossier du comptable sont à jour.",
                        "etat": etat_zero,
                    },
                },
            ],
        )
        page.locator("#liste-validation .ligne-validation").first.locator(
            '[data-action="valider"]'
        ).click()
        page.wait_for_selector("#voile-validation", state="hidden")
        assert page.locator("#resultat-a-valider").inner_text() == "0"
        assert page.locator("#bouton-valider-factures").is_hidden()
        assert "validée" in page.locator("#message").inner_text()
        appels = page.evaluate("window.__appels")
        assert any(
            appel["nom"] == "valider_facture" and appel["args"] == [13]
            for appel in appels
        )
        assert any(
            appel["nom"] == "refuser_facture" and appel["args"] == [11]
            for appel in appels
        )

        # Un événement de tri déjà en attente de validation alimente
        # « À valider », pas « À vérifier ».
        page.evaluate(
            "window.surEvenement({nature: 'anomalie', fichier: 'haute.pdf', "
            "a_valider: true, message: 'Montant élevé — en attente de validation'})"
        )
        assert page.locator("#resultat-a-valider").inner_text() == "1"
        assert page.locator("#resultat-a-verifier").inner_text() == "0"
        page.evaluate(
            "window.surEvenement({nature: 'anomalie', fichier: 'illisible.pdf', "
            "message: 'Lecture impossible'})"
        )
        assert page.locator("#resultat-a-valider").inner_text() == "1"
        assert page.locator("#resultat-a-verifier").inner_text() == "1"
    finally:
        page.close()
