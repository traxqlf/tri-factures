"""Tests réels, facultatifs, avec un compte de test.

Ils sont ignorés tant que les variables d'environnement ne sont pas fournies.
Aucun secret n'est écrit dans le dépôt. Pour les lancer :

    export FACTURE_AUTO_LIVE_GMAIL_ADRESSE="test@example.com"
    export FACTURE_AUTO_LIVE_GMAIL_MOT_DE_PASSE="mot-de-passe-application"
    export FACTURE_AUTO_LIVE_GEMINI_CLE="cle-api"
    export FACTURE_AUTO_LIVE_GEMINI_PDF="/chemin/vers/une-facture-de-test.pdf"
    export FACTURE_AUTO_LIVE_OUTLOOK_CLIENT_ID="identifiant-application"
    export FACTURE_AUTO_LIVE_OUTLOOK_REFRESH_TOKEN="jeton-de-rafraichissement"
    ./.venv/bin/python -m pytest -m live -q

Les tests Gmail et Outlook restent en lecture seule. Le test Gemini envoie
uniquement le PDF indiqué.
"""

from __future__ import annotations

import json
import os
from pathlib import Path

import pytest

from src import extractor, gmail_fetcher
from src import outlook_fetcher as of

pytestmark = pytest.mark.live


def _variable(nom: str) -> str:
    return os.environ.get(nom, "").strip()


def test_gmail_compte_de_test() -> None:
    adresse = _variable("FACTURE_AUTO_LIVE_GMAIL_ADRESSE")
    mot_de_passe = _variable("FACTURE_AUTO_LIVE_GMAIL_MOT_DE_PASSE")
    if not adresse or not mot_de_passe:
        pytest.skip("Compte Gmail de test non fourni (variables FACTURE_AUTO_LIVE_GMAIL_*).")

    ok, message = gmail_fetcher.verifier_connexion(adresse, mot_de_passe)
    assert ok, message


def test_gemini_compte_de_test() -> None:
    cle = _variable("FACTURE_AUTO_LIVE_GEMINI_CLE")
    chemin_pdf = _variable("FACTURE_AUTO_LIVE_GEMINI_PDF")
    if not cle or not chemin_pdf:
        pytest.skip(
            "Compte Gemini de test non fourni "
            "(FACTURE_AUTO_LIVE_GEMINI_CLE et FACTURE_AUTO_LIVE_GEMINI_PDF)."
        )

    resultat = extractor.extraire_avec_gemini(chemin_pdf, cle_api=cle)
    assert resultat is not None, extractor.derniere_erreur()
    assert resultat.numero_facture


def test_outlook_compte_de_test(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    client_id = _variable("FACTURE_AUTO_LIVE_OUTLOOK_CLIENT_ID")
    refresh_token = _variable("FACTURE_AUTO_LIVE_OUTLOOK_REFRESH_TOKEN")
    if not client_id or not refresh_token:
        pytest.skip(
            "Compte Outlook de test non fourni "
            "(FACTURE_AUTO_LIVE_OUTLOOK_CLIENT_ID et ..._REFRESH_TOKEN)."
        )

    jeton = tmp_path / "outlook_token.json"
    jeton.write_text(
        json.dumps(
            {"client_id": client_id, "refresh_token": refresh_token, "expires_at": 0},
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    monkeypatch.setattr(of, "OUTLOOK_JETON", jeton)
    jeton_acces = of.jeton_valide()
    profil = of._requete_json(f"{of.GRAPHE}/me", jeton=jeton_acces)
    assert profil.get("id") or profil.get("mail") or profil.get("userPrincipalName")
