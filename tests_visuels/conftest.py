"""Fixture Playwright de la revue visuelle."""

from __future__ import annotations

import os

import pytest

pytest.importorskip("playwright.sync_api", reason="Installez les dépendances dev")

from outils import SORTIE  # noqa: E402
from playwright.sync_api import Browser, sync_playwright  # noqa: E402


@pytest.fixture(scope="session")
def navigateur() -> Browser:
    SORTIE.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as playwright:
        # Le poste de développement a Chrome ; la CI installe Chromium.
        canal = os.environ.get("PLAYWRIGHT_CHANNEL", "chrome")
        try:
            navigateur = playwright.chromium.launch(channel=canal, headless=True)
        except Exception:
            navigateur = playwright.chromium.launch(headless=True)
        yield navigateur
        navigateur.close()
