"""Masquage et analyse des secrets dans les journaux.

Les journaux ne doivent jamais contenir une cle d'API, un mot de passe, un
jeton Outlook ou un en-tete d'autorisation. Ce module fournit :

- un formateur de journal qui masque ces valeurs avant l'ecriture ;
- une analyse des anciens journaux, qui signale les fuites sans afficher la
  valeur trouvee.

Usage en ligne de commande :

    python -m src.securite_logs
"""

from __future__ import annotations

import json
import logging
import logging.handlers
import re
import sys
from pathlib import Path

from src.config import LOG_DIR

MASQUE = "[secret masqué]"

#: Cles Google API (Gemini).
_CLE_GOOGLE = re.compile(r"AIza[0-9A-Za-z_-]{30,}")

#: Cles Anthropic et formats `sk-...`.
_CLE_ANTHROPIC = re.compile(r"\bsk-(?:ant-)?[A-Za-z0-9_-]{20,}")

#: En-tetes HTTP d'autorisation.
_AUTORISATION = re.compile(
    r"(?i)(\bBearer\s+)([A-Za-z0-9._~+/=-]{12,})"
)

#: Affectations du type `api_key=...`, `"refresh_token": "..."`,
#: `mot_de_passe: ...`.
_AFFECTATION = re.compile(
    rf"""(?ix)
    (?P<cle>
        ['"]?
        (?:api[_-]?key|gemini[_-]?api[_-]?key|anthropic[_-]?api[_-]?key|
           key|password|passwd|mot[_-]?de[_-]?passe|gmail[_-]?app[_-]?password|
           access[_-]?token|refresh[_-]?token|id[_-]?token|client[_-]?secret|
           secret|token)
        ['"]?
    )
    (?P<separateur>\s*[:=]\s*)
    (?P<valeur>(?!{re.escape(MASQUE)})['"]?[^\s'",;&]+)
    """
)

_TYPES_AFFECTATION = (
    ("api key", ("api_key", "apikey", "gemini_api_key", "anthropic_api_key")),
    ("mot de passe", ("password", "passwd", "mot_de_passe", "gmail_app_password")),
    ("jeton", ("access_token", "refresh_token", "id_token", "token")),
    ("secret client", ("client_secret", "secret")),
)


def rediger(texte: str) -> str:
    """Remplace les valeurs sensibles par un marqueur, sans changer le reste."""
    if not texte:
        return texte
    texte = _CLE_GOOGLE.sub(MASQUE, texte)
    texte = _CLE_ANTHROPIC.sub(MASQUE, texte)
    texte = _AUTORISATION.sub(lambda m: f"{m.group(1)}{MASQUE}", texte)
    texte = _AFFECTATION.sub(
        lambda m: f"{m.group('cle')}{m.group('separateur')}{MASQUE}", texte
    )
    return texte


def types_secrets(texte: str) -> list[str]:
    """Types de secrets presents dans un texte, sans retourner leur valeur."""
    if not texte:
        return []
    # Le motif ignore une valeur deja masquee, mais analyse le reste de la
    # ligne : une ligne mi-masquee ne passe donc plus pour propre.
    propre = texte
    trouves: list[str] = []
    if _CLE_GOOGLE.search(propre):
        trouves.append("cle Google")
    if _CLE_ANTHROPIC.search(propre):
        trouves.append("cle Anthropic")
    if _AUTORISATION.search(propre):
        trouves.append("autorisation HTTP")
    for etiquette, noms in _TYPES_AFFECTATION:
        for trouve in _AFFECTATION.finditer(propre):
            cle = trouve.group("cle").strip("'\"").lower()
            if cle in noms:
                trouves.append(etiquette)
                break
    return sorted(set(trouves))


def analyser_logs(dossier: Path | str | None = None) -> dict[str, object]:
    """Cherche des secrets dans les journaux actuels et leurs archives.

    Returns:
        Un compte rendu sans aucune valeur secrete : ``ok`` vaut False si au
        moins une fuite est trouvee, et ``fuites`` donne le fichier et le type
        de chaque fuite.
    """
    racine = Path(dossier) if dossier is not None else LOG_DIR
    if not racine.is_dir():
        return {"ok": True, "fichiers": 0, "lignes": 0, "fuites": []}
    stdout = racine / "gui_stdout.txt"
    fichiers = sorted(
        set(racine.glob("*.log*")) | ({stdout} if stdout.is_file() else set())
    )
    fuites: list[dict[str, object]] = []
    lignes = 0
    for fichier in fichiers:
        try:
            with fichier.open("r", encoding="utf-8", errors="replace") as flux:
                for numero, ligne in enumerate(flux, start=1):
                    lignes += 1
                    found = types_secrets(ligne)
                    if found:
                        fuites.append(
                            {
                                "fichier": fichier.name,
                                "ligne": numero,
                                "types": found,
                            }
                        )
        except OSError:
            continue
    return {
        "ok": not fuites,
        "fichiers": len(fichiers),
        "lignes": lignes,
        "fuites": fuites,
    }


class FormateurRedige(logging.Formatter):
    """Formateur standard dont le texte final, traces comprises, est masque."""

    def format(self, record: logging.LogRecord) -> str:
        return rediger(super().format(record))


def configurer_journalisation(
    chemin: Path | str,
    *,
    max_bytes: int = 5 * 1024 * 1024,
    backup_count: int = 3,
    console: bool = False,
    niveau: int = logging.INFO,
) -> None:
    """Installe le journal fichier masque, commun a tous les points d'entree.

    Les handlers existants sont conserves : les tests et l'interface ne doivent
    pas ajouter deux fois le meme fichier. L'analyse des anciens journaux est
    faite ici, une seule fois, et ne recopie jamais une valeur secrete.
    """
    destination = Path(chemin)
    destination.parent.mkdir(parents=True, exist_ok=True)
    racine = logging.getLogger()
    if racine.handlers:
        return
    racine.setLevel(niveau)

    fichier = logging.handlers.RotatingFileHandler(
        destination,
        maxBytes=max_bytes,
        backupCount=backup_count,
        encoding="utf-8",
    )
    fichier.setLevel(logging.DEBUG)
    fichier.setFormatter(
        FormateurRedige("%(asctime)s | %(levelname)-7s | %(name)s | %(message)s")
    )
    racine.addHandler(fichier)

    if console:
        console_handler = logging.StreamHandler(sys.stdout)
        console_handler.setLevel(niveau)
        console_handler.setFormatter(FormateurRedige("%(message)s"))
        racine.addHandler(console_handler)

    resultat = analyser_logs(destination.parent)
    if not resultat.get("ok"):
        logging.getLogger(__name__).warning("%s", resume_texte(resultat))


def resume_texte(resultat: dict[str, object]) -> str:
    """Phrase courte pour le journal de l'application."""
    if resultat.get("ok"):
        return (
            f"Analyse des secrets : aucun secret dans {resultat.get('fichiers', 0)} "
            "fichier(s) de journal."
        )
    fuites = resultat.get("fuites")
    nombre = len(fuites) if isinstance(fuites, list) else 0
    return (
        f"Analyse des secrets : {nombre} ligne(s) de journal contiennent un secret. "
        "Lancez « python -m src.securite_logs » pour connaitre les fichiers, puis "
        "supprimez ces anciens journaux."
    )


def main() -> int:
    resultat = analyser_logs()
    print(json.dumps(resultat, ensure_ascii=False, indent=2))
    return 0 if resultat.get("ok") else 1


if __name__ == "__main__":
    sys.exit(main())
