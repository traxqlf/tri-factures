"""Outils communs de la revue visuelle.

Les tests chargent la vraie page ``ui/index.html`` dans Chrome, avec une API
PyWebView simulée. Aucun fichier de facture n'est lu ou modifié.
"""

from __future__ import annotations

import json
from pathlib import Path

from playwright.sync_api import Browser, Page  # noqa: E402

RACINE = Path(__file__).resolve().parents[1]
PAGE = RACINE / "ui" / "index.html"
SORTIE = RACINE / "artifacts" / "revue_visuelle"
SAUVEGARDE_FICTIVE = {
    "date": "2026-12-14",
    "date_texte": "14/12/2026",
    "chemin": "/Users/camille/Factures/sauvegardes/2026-12-14",
    "fichiers": 104,
    "chiffree": True,
}


def etat_interface(
    *,
    tableaux: dict | None = None,
    bilan: dict | None = None,
    fichiers: int = 0,
    en_cours: bool = False,
    a_valider: int = 0,
    mails_ignores: int = 0,
    avertissements_factures: list[str] | None = None,
) -> dict:
    """État minimal mais complet, semblable à celui envoyé par l'application."""
    vide = {
        "nombre": 0,
        "factures": [],
        "tva_mois": [],
        "totaux": {"ht": 0.0, "tva": 0.0, "ttc": 0.0},
    }
    factures = tableaux or vide
    nombre_factures = int(factures.get("nombre", 0))
    resultat = bilan or {"factures": 0, "doublons": 0, "a_verifier": 0}
    return {
        "reglages": {
            "dossier_entree": "/Users/camille/Factures/Arrivée",
            "dossier_archives": "/Users/camille/Factures/Rangées",
            "fichier_suivi_excel": "/Users/camille/Factures/Suivi général.xlsx",
            "fichier_tva_excel": "/Users/camille/Factures/Calcul de la TVA.xlsx",
            "dossier_comptable": "/Users/camille/Factures/Comptable",
            "dossier_copie_sauvegardes": "",
            "fournisseur_ia": "gemini",
            "cle_enregistree": True,
            "cle_masquee": "••••••••4F2A",
            "gmail_adresse": "camille@exemple.fr",
            "gmail_connecte": True,
            "gmail_actif": True,
            "outlook_configure": False,
            "outlook_client_id": "",
            "recherche_depuis": "2026-01-01",
            "derniere_recherche": "2026-12-04T11:30" if nombre_factures else "",
            "derniere_recherche_nombre": str(nombre_factures) if nombre_factures else "",
            "tri_tva": "date",
        },
        "fichiers": fichiers,
        "en_cours": en_cours,
        "tableaux": factures,
        "bilan": resultat,
        "a_valider": a_valider,
        "mails_ignores": mails_ignores,
        "avertissements_factures": avertissements_factures or [],
        "gmail": {
            "gmail_connecte": True,
            "gmail_adresse": "camille@exemple.fr",
            "gmail_actif": True,
        },
        "outlook": {
            "outlook_disponible": False,
            "outlook_connecte": False,
            "outlook_adresse": "",
            "outlook_dossiers": [],
            "outlook_actif": False,
        },
        "auto": {
            "auto_disponible": True,
            "auto_actif": False,
            "auto_heure": "18:00",
            "auto_prochain": "",
            "auto_dernier_texte": "",
        },
        "sauvegarde": {
            "sauvegarde_texte": "Dernière sauvegarde automatique : le 8 décembre 2026.",
            "sauvegarde_prochaine": "Prochaine sauvegarde : le 15 décembre 2026.",
        },
        "relances": {"fournisseurs": []},
        "ressemblances": {"paires": []},
        "paiements": {"total": 0, "montant_total": 0.0, "factures": []},
    }


def dessiner_tableaux(
    *,
    nombre: int = 3,
    avertissements: list[str] | None = None,
    a_verifier: int = 0,
    doublons: int = 0,
) -> tuple[dict, dict]:
    """Tableau de bord et bilan cohérents pour les captures."""
    if nombre == 0:
        return (
            {
                "nombre": 0,
                "factures": [],
                "tva_mois": [],
                "totaux": {"ht": 0.0, "tva": 0.0, "ttc": 0.0},
            },
            {"factures": 0, "doublons": 0, "a_verifier": 0},
        )
    factures = [
        {
            "date": "2026-12-03",
            "fournisseur": "MOTOSERVICE ALES",
            "numero": "FA-2026-118",
            "type": "FACTURE",
            "montant_ttc": 1240.5,
        },
        {
            "date": "2026-11-28",
            "fournisseur": "ASSURANCE MOTO",
            "numero": "A-7781",
            "type": "FACTURE",
            "montant_ttc": 386.2,
        },
        {
            "date": "2026-11-14",
            "fournisseur": "ADIDAS FRANCE",
            "numero": "ADI-9021",
            "type": "AVOIR",
            "montant_ttc": -129.99,
        },
    ][:nombre]
    tableaux = {
        "nombre": len(factures),
        "factures": factures,
        "tva_mois": [
            {
                "mois": "2026-12",
                "base": 1033.75,
                "tva": 206.75,
                "ttc": 1240.5,
                "nombre": 1,
                "fournisseurs": ["MOTOSERVICE ALES"],
            },
            {
                "mois": "2026-11",
                "base": 213.5,
                "tva": 42.71,
                "ttc": 256.21,
                "nombre": 2,
                "fournisseurs": ["ADIDAS FRANCE", "ASSURANCE MOTO"],
            },
        ],
        "totaux": {"ht": 1247.25, "tva": 249.46, "ttc": 1496.71},
    }
    bilan = {
        "factures": len(factures),
        "doublons": doublons,
        "a_verifier": a_verifier,
        "avertissements": avertissements or [],
    }
    return tableaux, bilan


def ouvrir_interface(
    navigateur: Browser,
    etat: dict,
    *,
    recherche: dict | None = None,
    sauvegardes: list[dict] | None = None,
    delai_verification: int = 0,
    refus_verifications: dict[str, dict] | None = None,
    reponse_import: dict | None = None,
    factures_a_valider: dict | None = None,
    reponses_api: dict | None = None,
) -> Page:
    """Charge la page et installe une API PyWebView simulée.

    ``refus_verifications`` associe le chemin d'une sauvegarde à la réponse de
    refus que l'application renvoie pour ce dossier. ``reponse_import`` est la
    réponse renvoyée par ``importer_tableau`` ; elle peut être modifiée ensuite
    via ``window.__reponseImport``. ``factures_a_valider`` est la réponse de
    ``lister_factures_a_valider`` et ``reponses_api`` permet de remplacer
    n'importe quelle réponse ; les deux sont modifiables via
    ``window.__reponsesApi``.
    """
    page = navigateur.new_page(
        viewport={"width": 1440, "height": 1000},
        locale="fr-FR",
        device_scale_factor=1,
    )
    donnees = json.dumps(etat, ensure_ascii=False)
    resultats = json.dumps(recherche or {"total": 0, "resultats": []}, ensure_ascii=False)
    liste_sauvegardes = json.dumps(
        sauvegardes if sauvegardes is not None else [SAUVEGARDE_FICTIVE],
        ensure_ascii=False,
    )
    refus = json.dumps(refus_verifications or {}, ensure_ascii=False)
    reponse = json.dumps(reponse_import, ensure_ascii=False)
    a_valider = json.dumps(
        factures_a_valider or {"total": 0, "factures": []}, ensure_ascii=False
    )
    reponses = json.dumps(reponses_api or {}, ensure_ascii=False)
    page.add_init_script(
        """
        (() => {
          const etatInitial = %s;
          const reponseRecherche = %s;
          const listeSauvegardes = %s;
          const delaiVerification = %s;
          const refusVerifications = %s;
          window.__appels = [];
          window.__etatMock = etatInitial;
          window.__reponseImport = %s;
          window.__reponsesApi = Object.assign(
            { lister_factures_a_valider: %s },
            %s
          );
          const api = new Proxy({}, {
            get(_cible, nom) {
              return async (...args) => {
                window.__appels.push({ nom: String(nom), args });
                if (
                  window.__reponsesApi &&
                  Object.prototype.hasOwnProperty.call(window.__reponsesApi, nom)
                ) {
                  const reponseApi = window.__reponsesApi[nom];
                  return typeof reponseApi === "function"
                    ? reponseApi(...args)
                    : reponseApi;
                }
                if (nom === "etat_initial" || nom === "rafraichir") {
                  return window.__etatMock;
                }
                if (nom === "lister_sauvegardes") {
                  return { ok: true, sauvegardes: listeSauvegardes };
                }
                if (nom === "verifier_restauration") {
                  const refus = refusVerifications[String(args[0])];
                  if (refus) {
                    if (delaiVerification > 0) {
                      await new Promise((resolve) =>
                        setTimeout(resolve, delaiVerification)
                      );
                    }
                    return refus;
                  }
                  if (delaiVerification > 0) {
                    await new Promise((resolve) =>
                      setTimeout(resolve, delaiVerification)
                    );
                  }
                  return {
                    ok: true,
                    fichiers: 104,
                    chiffree: true,
                    message:
                      `Sauvegarde vérifiée : ${args[0]}. Manifeste et empreintes valides. Clé de déchiffrement vérifiée.`,
                  };
                }
                if (nom === "restaurer_sauvegarde") {
                  return {
                    ok: true,
                    fichiers: 103,
                    destination: "/tmp/facture-auto-reprise-test",
                    message:
                      "Restauration terminée : 103 fichier(s) restauré(s) dans un dossier temporaire. Les données actuelles n'ont pas été modifiées.",
                  };
                }
                if (nom === "ouvrir_restauration") {
                  return true;
                }
                if (nom === "choisir_sauvegarde") {
                  return { ok: false, annule: true };
                }
                if (nom === "lancer_tri") {
                  return { demarre: true };
                }
                if (nom === "arreter_tri") {
                  return { arret: true, message: "Arrêt demandé. Le tri s'arrête après la facture en cours." };
                }
                if (nom === "rechercher_dans_mes_factures") {
                  return reponseRecherche;
                }
                if (nom === "importer_tableau" && window.__reponseImport) {
                  return window.__reponseImport;
                }
                return { ok: true, etat: window.__etatMock };
              };
            }
          });
          window.pywebview = { api };
        })();
        """
        % (
            donnees,
            resultats,
            liste_sauvegardes,
            delai_verification,
            refus,
            reponse,
            a_valider,
            reponses,
        )
    )
    page.goto(PAGE.as_uri())
    page.add_style_tag(
        content="""
        *, *::before, *::after {
          animation-duration: 0s !important;
          transition-duration: 0s !important;
        }
        """
    )
    page.evaluate("window.dispatchEvent(new Event('pywebviewready'))")
    page.wait_for_function(
        "() => document.querySelector('#resultat-factures') && "
        "document.querySelector('#resultat-factures').textContent.trim() !== ''"
    )
    return page


def refus_manifeste_absent(dossier: Path) -> dict:
    """Réponse réelle de l'application pour un dossier sans manifeste.

    L'API est créée sans son constructeur : aucun réglage réel n'est lu ou
    écrit. Seul le dossier temporaire du test est examiné.
    """
    from src.api_gui import Api

    api = Api.__new__(Api)
    return api.verifier_restauration(str(dossier))


def capture(page: Page, nom: str, *, plein_ecran: bool = True) -> Path:
    chemin = SORTIE / nom
    # Une capture pleine page avec un en-tête collant le fige au milieu du
    # document si la page est défilée. On revient toujours en haut.
    page.evaluate("window.scrollTo(0, 0)")
    page.screenshot(
        path=str(chemin),
        full_page=plein_ecran,
        animations="disabled",
        caret="hide",
    )
    return chemin


def scanner_accessibilite(page: Page, nom: str) -> dict:
    from axe_playwright_python.sync_playwright import Axe

    resultat = Axe().run(page)
    donnees = resultat.response
    (SORTIE / f"accessibilite-{nom}.json").write_text(
        json.dumps(donnees, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    return donnees
